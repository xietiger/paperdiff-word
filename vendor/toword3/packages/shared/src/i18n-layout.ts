/**
 * 排版相关的英文对照：字体、字号（fonts.ts）、段落类型与各种选项、预设模板（layout.ts）、
 * 格式摘要（layoutStyleSummary）、段落识别依据（packages/layout 的 detect.ts）。
 * 一键排版、格式转换共用。规则见 ./i18n.ts。
 */
import { tr, type Dict, type Pattern } from './i18n.ts';

/** 中文字体的英文名：只改显示，下拉框的 value 还是中文名（写进 Word 的就是它） */
const FONTS: Record<string, string> = {
  '宋体': 'SimSun', '新宋体': 'NSimSun', '黑体': 'SimHei', '楷体': 'KaiTi', '仿宋': 'FangSong',
  '微软雅黑': 'Microsoft YaHei', '等线': 'DengXian', '隶书': 'LiSu', '幼圆': 'YouYuan',
  '方正小标宋简体': 'FZXiaoBiaoSong', '方正书宋简体': 'FZShuSong', '方正黑体简体': 'FZHei',
  '方正楷体简体': 'FZKai', '方正仿宋简体': 'FZFangSong', '楷体_GB2312': 'KaiTi_GB2312',
  '仿宋_GB2312': 'FangSong_GB2312', '华文中宋': 'STZhongsong', '华文宋体': 'STSong',
  '华文楷体': 'STKaiti', '华文仿宋': 'STFangsong', '华文黑体': 'STHeiti', '华文细黑': 'STXihei',
  '苹方-简': 'PingFang SC', '冬青黑体简体中文': 'Hiragino Sans GB', '思源宋体': 'Source Han Serif',
  '思源黑体': 'Source Han Sans', '霞鹜文楷': 'LXGW WenKai',
};

/** 中文字号：初号…小六 */
const SIZES: Record<string, string> = {
  '初号': 'Size 0', '小初': 'Small 0', '一号': 'Size 1', '小一': 'Small 1', '二号': 'Size 2',
  '小二': 'Small 2', '三号': 'Size 3', '小三': 'Small 3', '四号': 'Size 4', '小四': 'Small 4',
  '五号': 'Size 5', '小五': 'Small 5', '六号': 'Size 6', '小六': 'Small 6',
};
const SIZE_RE = Object.keys(SIZES).join('|');

const ALIGN: Record<string, string> = {
  '左对齐': 'Left', '居中': 'Center', '右对齐': 'Right', '两端对齐': 'Justify',
};

/** layoutStyleSummary 拼出来的一段：「宋体 / Times New Roman · 小四（12） · 加粗 · 1.5 倍行距 …」 */
function summaryPart(p: string): string | null {
  if (!/[一-鿿]/.test(p)) return p;
  let m: RegExpMatchArray | null;
  if ((m = p.match(/^(.+?) \/ (.+)$/))) return `${FONTS[m[1]] ?? m[1]} / ${FONTS[m[2]] ?? m[2]}`;
  if (FONTS[p]) return FONTS[p];
  if ((m = p.match(new RegExp(`^(${SIZE_RE})（([\\d.]+)）$`)))) return `${SIZES[m[1]]} (${m[2]}pt)`;
  if ((m = p.match(/^([\d.]+)pt$/))) return p;
  if (p === '加粗') return 'Bold';
  if (p === '倾斜') return 'Italic';
  if (ALIGN[p]) return ALIGN[p];
  if (p === '单倍行距') return 'Single spacing';
  if ((m = p.match(/^固定值 ([\d.]+) 磅$/))) return `Exactly ${m[1]}pt`;
  if ((m = p.match(/^([\d.]+) 倍行距$/))) return `${m[1]}× line spacing`;
  if ((m = p.match(/^段前 ([\d.]+) 段后 ([\d.]+) 磅$/))) return `${m[1]}pt before, ${m[2]}pt after`;
  if ((m = p.match(/^悬挂缩进 ([\d.]+) 字符$/))) return `Hanging indent ${m[1]} chars`;
  if ((m = p.match(/^首行缩进 ([\d.]+) 字符$/))) return `First-line indent ${m[1]} chars`;
  if ((m = p.match(/^左缩进 ([\d.]+) cm$/))) return `Left indent ${m[1]} cm`;
  return null;
}

const patterns: Pattern[] = [
  [new RegExp(`^(${SIZE_RE}) \\(([\\d.]+)pt\\)$`), (_m, s, pt) => `${SIZES[s]} (${pt}pt)`],
  // 格式摘要：每一段都认得才整句换，有一段不认得就不动（免得半中半英）
  [/^.+ · .+$/, (all) => {
    const parts = all.split(' · ').map(summaryPart);
    return parts.every((x) => x != null) ? parts.join(' · ') : null;
  }],
  // 纸张下拉：「Letter（美国信纸）  21.59 × 27.94 cm」= 名称 + 尺寸
  [/^(.+?)\s+([\d.]+ × [\d.]+ cm)$/, (_m, n, size) => { const e = tr(n); return e !== n ? `${e}  ${size}` : null; }],
  // 段落识别依据（结构列表里悬停看到的）
  [/^连续的「(.+)」编号，按列表处理$/, (_m, k) => `Consecutive “${tr(k)}” numbering — treated as a list`],
  [/^「(.+)」式编号 → (\d) 级$/, (_m, k, lv) => `“${tr(k)}”-style numbering → level ${lv}`],
  [/^整段加粗的短句（([\d.]+)pt）→ (\d) 级$/, 'Short all-bold line ($1pt) → level $2'],
  [/^上次排版的样式「(.+)」$/, 'Style from a previous formatting: “$1”'],
  [/^样式「(.+)」$/, 'Style “$1”'],
  [/^目录项（样式「(.+)」），保持原样$/, 'Contents entry (style “$1”), kept as is'],
  [/^以「(.+)…」开头$/, 'Starts with “$1…”'],
  [/^以「(.+)」开头$/, 'Starts with “$1”'],
  [/^大纲级别 (\d) 级$/, 'Outline level $1'],
  [/^分图标注「(.+)」（紧跟图片）$/, 'Sub-figure label “$1” (right after an image)'],
  [/^常见章节名「(.+)」$/, 'Common section name “$1”'],
  [/^紧跟(.+)、以「(.+)」开头$/, (_m, a, b) => `Right after ${tr(a)}, starts with “${b}”`],
  [/^紧跟(.+)、以标号「(.+)」开头$/, (_m, a, b) => `Right after ${tr(a)}, starts with the mark “${b}”`],
  [/^文末声明「(.+)」，按正文排$/, 'Back-matter statement “$1” — formatted as body text'],
  [/^文末声明（样式「(.+)」），按正文排$/, 'Back-matter statement (style “$1”) — formatted as body text'],
  [/^文章类型（样式「(.+)」），保持原样$/, 'Article type line (style “$1”), kept as is'],
];

export const LAYOUT_EN: Dict = {
  exact: {
    ...FONTS,
    ...SIZES,
    ...ALIGN,

    // 字体分组
    '通用（Windows / Word 自带）': 'Common (bundled with Windows / Word)',
    '公文规范用字': 'Official document fonts',
    'macOS 自带': 'Bundled with macOS',
    '开源（需自行安装）': 'Open source (install yourself)',
    '衬线（论文正文常用）': 'Serif (common for body text)',
    '无衬线': 'Sans-serif',
    '系统自带': 'System',
    '需自行安装': 'Install yourself',

    // 段落类型（ROLE_META）
    '论文标题': 'Paper title',
    '作者信息': 'Author info',
    '作者单位': 'Affiliation',
    '摘要标题': 'Abstract heading',
    '摘要正文': 'Abstract body',
    '关键词': 'Keywords',
    '一级标题': 'Heading 1',
    '二级标题': 'Heading 2',
    '三级标题': 'Heading 3',
    '四级标题': 'Heading 4',
    '正文': 'Body text',
    '列表项': 'List item',
    '脚注': 'Footnotes',
    '图片': 'Image',
    '图题': 'Figure caption',
    '表题': 'Table caption',
    '图表注': 'Figure/table note',
    '公式': 'Equation',
    '参考文献条目': 'Reference entry',
    '表格文字': 'Table text',
    '保持原样': 'Keep as is',
    '文献条目': 'Reference',
    '摘要二字': '“Abstract” label',

    // 页眉、页码、编号等选项
    '章序及章标题': 'Chapter number & title',
    '固定文字': 'Fixed text',
    '正文第一章（摘要、目录不要）': 'Chapter 1 of the body (not abstract or contents)',
    '第一页': 'First page',
    '目录': 'Contents',
    '摘要': 'Abstract',
    '第 1 页': 'Page 1',
    '第 1 页 共 N 页': 'Page 1 of N',
    '第一章': 'Chapter 1',
    '指定的标题': 'A chosen heading',
    '罗马数字 Ⅰ Ⅱ Ⅲ': 'Roman numerals Ⅰ Ⅱ Ⅲ',
    '罗马数字 i ii iii': 'Roman numerals i ii iii',
    '不显示页码': 'No page numbers',
    '不添加（保持原样）': 'Don\'t add (keep as is)',
    '全文连续：(1) (2) (3)': 'Continuous: (1) (2) (3)',
    '按章：(2.1) (2.2)': 'By chapter: (2.1) (2.2)',
    '按章：(2-1) (2-2)': 'By chapter: (2-1) (2-2)',
    '不要序号': 'No numbers',
    '标准格式（GB/T 7714）：[1,3,5] [2-4]': 'Standard (GB/T 7714): [1,3,5] [2-4]',
    '逐个标注：[1][3][5] [2][3][4]': 'One by one: [1][3][5] [2][3][4]',
    '排成上标（GB/T 7714 顺序编码制）': 'Superscript (GB/T 7714 numeric)',
    '与正文平排（如 IEEE）': 'Inline with text (e.g. IEEE)',
    '不标注': 'No highlight',
    '蓝色文字': 'Blue text',
    '品红色文字': 'Magenta text',
    '黄色高亮': 'Yellow highlight',
    '没编号时自动添加': 'Add when missing',
    '统一重新编号': 'Renumber all',
    '第1章 / 1.1': '第1章 (Chapter 1) / 1.1',
    '第一章 / 1.1': '第一章 (Chapter one) / 1.1',
    '一、/（一）/ 1.': '一、/（一）/ 1. (Chinese numerals)',
    '最高一级标题算章': 'Top-level headings are chapters',
    '一级=章，二级=节': 'Level 1 = chapter, level 2 = section',
    '全文连续：图1、表1': 'Continuous: Figure 1, Table 1',
    '按章：图1.1、表1.1': 'By chapter: Figure 1.1, Table 1.1',
    '按章：图1-1、表1-1': 'By chapter: Figure 1-1, Table 1-1',
    '第X章': 'Chapter X',
    '第X节': 'Section X',

    // 预设模板（名称、分组、说明）
    '通用': 'General',
    '学位论文': 'Thesis',
    '期刊投稿': 'Journal submission',
    '中文论文（通用）': 'Chinese paper (general)',
    '小四宋体 1.5 倍行距，黑体标题，国标三线表。课程论文、期刊投稿通用':
      'Small 4 SimSun body, 1.5 line spacing, SimHei headings, GB three-line tables. For course papers and journal submissions',
    '中文学位论文（通用）': 'Chinese thesis (general)',
    '正文小四宋体 1.5 倍行距，章标题小三宋体加粗居中、每章另起一页，页码从第一章编，奇偶页页眉（偶数页的校名请改成自己学校的）。学校没有专门模板时用它':
      'Small 4 SimSun body, 1.5 line spacing; chapter titles Small 3 SimSun bold and centered, each chapter on a new page; page numbers start at Chapter 1; odd/even page headers (change the university name on even pages to yours). Use it when your university has no template of its own',
    '英文论文（APA 第 7 版）': 'English paper (APA 7th)',
    'Times New Roman 12pt，正文两端对齐 1.5 倍行距，APA 五级标题，参考文献悬挂缩进':
      'Times New Roman 12pt, justified body, 1.5 line spacing, APA five heading levels, hanging-indent references',
    '英文期刊投稿（通用）': 'English journal submission (general)',
    '英文期刊投稿稿：正文两端对齐 1.5 倍行距，标题左对齐，booktabs 三线表':
      'English journal manuscript: justified body, 1.5 line spacing, left-aligned headings, booktabs three-line tables',
    '公文（GB/T 9704）': 'Official document (GB/T 9704)',
    '二号小标宋标题，三号仿宋正文固定值 28 磅，国标版心':
      'Size 2 FZXiaoBiaoSong title, Size 3 FangSong body at exactly 28pt, standard type area',
    '简洁报告': 'Simple report',
    '微软雅黑标题，正文段后留白不缩进，普通全框线表格':
      'Microsoft YaHei headings, body with space after and no indent, plain full-grid tables',
    'Elsevier 期刊投稿': 'Elsevier journal submission',
    'Times New Roman 12pt，正文两端对齐 1.5 倍行距，四边 2.5 cm。以目标期刊的 Guide for Authors 为准':
      'Times New Roman 12pt, justified body, 1.5 line spacing, 2.5 cm margins. Follow the target journal\'s Guide for Authors',
    'Taylor & Francis 期刊（通用）': 'Taylor & Francis journals (general)',
    'T&F 官方 Word 模板：Times 12pt、1.5 倍行距，题目 14pt 加粗，作者单位斜体':
      'Official T&F Word template: Times 12pt, 1.5 line spacing, 14pt bold title, italic affiliations',
    'MDPI 期刊（Energies 等全系）': 'MDPI journals (Energies and all others)',
    'MDPI 官方模板：Palatino 10pt，正文左缩进 4.6 cm，单位 8pt。Energies、Sensors 等全系通用':
      'Official MDPI template: Palatino 10pt, body indented 4.6 cm from the left, 8pt affiliations. Works for Energies, Sensors and all MDPI journals',
    'Frontiers 期刊（通用）': 'Frontiers journals (general)',
    'Frontiers 官方 Word 模板：Times 12pt 单倍行距，题目 16pt 加粗居中，Letter 纸':
      'Official Frontiers Word template: Times 12pt single spacing, 16pt bold centered title, Letter paper',
    'ACS 美国化学会期刊（投稿稿）': 'ACS journals (submission draft)',
    'ACS 官方投稿模板：Times 12pt 双倍行距，题目 22pt 居中，作者斜体居中，Letter 纸':
      'Official ACS submission template: Times 12pt double spacing, 22pt centered title, italic centered authors, Letter paper',
    'IEEE 会议论文（A4）': 'IEEE conference paper (A4)',
    'IEEE 官方会议模板：Times 10pt，题目 24pt，A4 页边距。分栏保持原稿（双栏请用 IEEE 模板写）':
      'Official IEEE conference template: Times 10pt, 24pt title, A4 margins. Columns are kept as in your file (write in the IEEE template for two columns)',
    'JEET 电气工程与技术（Springer）': 'JEET — Journal of Electrical Engineering & Technology (Springer)',
    'Journal of Electrical Engineering & Technology 官方模板：Times 10pt，题目 16pt。分栏保持原稿':
      'Official Journal of Electrical Engineering & Technology template: Times 10pt, 16pt title. Columns are kept as in your file',
    '清华大学 研究生（硕士 / 博士）': 'Tsinghua University · Graduate (Master\'s / PhD)',
    '按清华《研究生学位论文写作指南》（2025）：宋体小四固定值 20 磅，章标题三号黑体，四边 3 cm':
      'Per Tsinghua\'s Graduate Thesis Writing Guide (2025): SimSun Small 4 at exactly 20pt, chapter titles Size 3 SimHei, 3 cm margins',
    '北京大学 研究生（硕士 / 博士）': 'Peking University · Graduate (Master\'s / PhD)',
    '按北大《研究生学位论文写作指南》（2014）：宋体小四固定值 20 磅，章标题三号黑体，上 3 下 2.5 左右 2.6 cm':
      'Per PKU\'s Graduate Thesis Writing Guide (2014): SimSun Small 4 at exactly 20pt, chapter titles Size 3 SimHei, margins 3 cm top, 2.5 cm bottom, 2.6 cm left/right',
    '南京信息工程大学 研究生（硕士 / 博士）': 'NUIST · Graduate (Master\'s / PhD)',
    '按南信大 2026 版研究生学位论文撰写规范：正文小四宋体 1.5 倍行距，章标题小三宋体加粗居中，奇偶页页眉，图表公式按章编号':
      'Per NUIST\'s 2026 graduate thesis guidelines: Small 4 SimSun body, 1.5 line spacing, chapter titles Small 3 SimSun bold and centered, odd/even page headers, figures, tables and equations numbered by chapter',
    '南京信息工程大学 本科毕业论文': 'NUIST · Undergraduate thesis',
    '按南信大本科撰写排版规范：正文宋体五号 1.25 倍行距，一级标题黑体四号顶格，上下 2.5 左右 3 cm':
      'Per NUIST\'s undergraduate formatting rules: SimSun Size 5 body, 1.25 line spacing, level-1 headings SimHei Size 4 flush left, margins 2.5 cm top/bottom, 3 cm left/right',
    '浙江大学 本科毕业论文': 'Zhejiang University · Undergraduate thesis',
    '按浙大本科编写规则与理工科院系模板：仿宋小四 1.5 倍行距，章标题三号仿宋加粗，上左 2.5 下右 2 cm':
      'Per ZJU\'s undergraduate rules and science/engineering template: FangSong Small 4, 1.5 line spacing, chapter titles Size 3 FangSong bold, margins 2.5 cm top/left, 2 cm bottom/right',

    // 段落识别依据
    '以「关键词」开头': 'Starts with “关键词” (Keywords)',
    '以「摘要：」开头': 'Starts with “摘要：” (Abstract:)',
    '以「Abstract—」开头': 'Starts with “Abstract—”',
    '位于「参考文献」之后': 'After “参考文献” (References)',
    '位于「摘要」标题之后': 'After the “摘要” (Abstract) heading',
    '位于「摘要：」与「关键词」之间': 'Between “摘要：” and “关键词”',
    '位于表格内': 'Inside a table',
    '位于题目与摘要 / 正文标题之间': 'Between the title and the abstract / first heading',
    '位于题目与摘要之间、像作者单位（机构名、邮箱或标号）': 'Between the title and the abstract, looks like an affiliation (institution, e-mail or footnote mark)',
    '文章类型（Article / Review 等），保持原样': 'Article type line (Article / Review …), kept as is',
    '公式图片（图片 + 公式编号）': 'Equation image (image + equation number)',
    '参考文献标题': 'References heading',
    '只含图片': 'Image only',
    '只含嵌入的图（Visio、Origin 等对象）': 'Embedded figure only (Visio, Origin or similar objects)',
    '扁长的小图片、后面没有图题：像截图贴进来的公式': 'A short, wide image with no caption — looks like a pasted equation screenshot',
    '文字写的公式（导出时转成 Word 公式，点它可以编辑）': 'Equation typed as text (converted to a Word equation on export; click to edit)',
    '文章信息（编号、分类号、基金、作者简介等），保持原样': 'Article info (IDs, classification, funding, author bios…), kept as is',
    '封面，保持原样': 'Cover page, kept as is',
    '声明页，保持原样': 'Declaration page, kept as is',
    '空段落': 'Empty paragraph',
    '自动编号的列表项': 'Auto-numbered list item',
    '整段加粗的短句': 'Short all-bold line',
    '只含公式对象（MathType 等）': 'Equation object only (MathType or similar)',
    '只含公式': 'Equation only',
    '套了标题 1 样式、紧跟着摘要：是题目': 'Heading 1 style right before the abstract — the title',
    '文档开头的短段落': 'A short paragraph at the start of the document',
    '英文摘要前的题目': 'Title before the English abstract',
    '一、': '一、',
    '（一）': '（一）',
    '题注样式': 'Caption style',
    '目录标题，保持原样（「目录与图表索引」里可以重新生成）': 'Contents title, kept as is (can be regenerated under “Contents & figure index”)',
    '目录项，保持原样（「目录与图表索引」里可以重新生成）': 'Contents entry, kept as is (can be regenerated under “Contents & figure index”)',
    '图表索引的标题，保持原样（「目录与图表索引」里可以重新生成）': 'Figure index title, kept as is (can be regenerated under “Contents & figure index”)',
    '图表索引的条目，保持原样（「目录与图表索引」里可以重新生成）': 'Figure index entry, kept as is (can be regenerated under “Contents & figure index”)',
  },
  patterns,
};
