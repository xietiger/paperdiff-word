/**
 * 冒烟：拿 spike/layout/fixtures 里两份乱格式样例，识别一遍、每套模板导出一遍。
 *
 *   npm run smoke -w @toword/layout
 *
 * 检查三件事：
 *   1. 识别结果对得上样例里埋的每一处（题目、作者、摘要、各级标题、列表、图表题、参考文献）
 *   2. 导出的 document.xml / styles.xml 是良构的 XML（标签配对）—— 坏一个 Word 就打不开
 *   3. 清理规则真的生效了：段首空格没了、直接字体没了、表格样式换了
 *
 * 另有一份仿期刊投稿模板（journal-template-cn.docx，spike/layout/make_template_fixture.py 生成）：
 * 检查「从模板提取排版方案」—— 识别、批注解析、示范段落统计、按提取的方案排回去。
 *
 * 产物落在 spike/layout/out/，可以直接用 Word 打开看。
 */
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';
import { convert } from '@toword/crossref';
import { scanTags } from '@toword/crossref/xml';
import {
  LAYOUT_PRESETS, NO_HEADER, NO_LINE_NUMBERS, NO_PAGE_NUMBER, NO_TOC, PAPER_CM, emptyRules, equationLabels, hExists, headingLabels, normalizeCols, referenceIds, ruleGroups, tocMainAt, duplicateCaptions,
  tableShape, abstractHeads, normalizeLayoutProfile, captionLabels, pageStartAt, abstractStarts,
  type BlockRole, type LayoutBlock, type LayoutPara, type LayoutProfile, type LayoutTable, type TableRules,
} from '@toword/shared/layout';
import { analyze, format, template } from './index.ts';
import { parseSpecText } from './specs.ts';
import { linearToLatex, looksLikeTextFormula, textFormulaOf } from '@toword/shared/textmath';
import { latexToOmml } from './latex.ts';

const root = fileURLToPath(new URL('../../../spike/layout/', import.meta.url));
const outDir = `${root}out/`;
mkdirSync(outDir, { recursive: true });

let failed = 0;
const check = (ok: boolean, msg: string) => {
  console.log(`${ok ? '  ok  ' : ' FAIL '} ${msg}`);
  if (!ok) failed++;
};

function paras(blocks: LayoutBlock[], out: LayoutPara[] = []): LayoutPara[] {
  for (const b of blocks) {
    if (b.k === 'p') out.push(b);
    else for (const r of b.rows) for (const c of r.cells) paras(c.blocks, out);
  }
  return out;
}
const textOf = (p: LayoutPara) => `${p.label ? `${p.label} ` : ''}${p.runs.map((r) => (r.k === 't' ? r.s : r.k === 'tab' ? '\t' : '')).join('')}`.trim();

/**
 * 「中文学位论文（通用）」2026-10 改版前那套非样式设置：不加页码、不生成目录、章节编号「没编号时才加、第1章」、
 * 图表题和公式不重编、引用标号不动、「关键词：」字号字体跟内容。
 * 目录、页码、关键词这些测机制的用例拿它当底子，不跟着预设的默认值变
 */
function legacyThesis(): LayoutProfile {
  const t = LAYOUT_PRESETS.find((x) => x.id === 'cnThesis')!;
  return {
    ...t,
    page: { ...t.page, pageNumber: { ...NO_PAGE_NUMBER }, header: { ...NO_HEADER }, toc: { ...NO_TOC } },
    headings: { mode: 'auto', style: 'chapterNum', base: 'top', start: 1 },
    equation: { ...t.equation, numbering: 'none' },
    references: { ...t.references, citeSup: 'keep' },
    keywordsLabel: { sizePt: null, cnFont: null, enFont: null, bold: true, italic: false },
    captionNumbering: 'keep',
    abstractBreak: 'keep',
  };
}

/** 标签是否两两配对 —— 不是完整的 XML 校验，但字符串改写最容易坏的就是这个 */
function wellFormed(xml: string): string | null {
  const stack: string[] = [];
  for (const t of scanTags(xml)) {
    if (t.selfClosing) continue;
    if (t.closing) {
      const top = stack.pop();
      if (top !== t.name) return `</${t.name}> 对上了 <${top}>（位置 ${t.start}）`;
    } else stack.push(t.name);
  }
  return stack.length ? `未闭合：${stack.slice(-3).join(' > ')}` : null;
}

const EXPECT: Record<string, [string, BlockRole][]> = {
  'messy-cn.docx': [
    ['基于深度学习的城市交通流量预测研究', 'title'],
    ['张三，李四', 'author'],
    ['（某某大学', 'author'],
    ['摘要：', 'abstract'],
    ['关键词：', 'keywords'],
    ['1 引言', 'h1'],
    ['随着城市化', 'body'],
    ['1.1 研究背景', 'h2'],
    ['本节整段加粗', 'body'],
    ['1.2 研究现状', 'h2'],
    ['1. 基于统计模型', 'body'],
    ['2 研究方法', 'h1'],
    ['2.1 模型结构', 'h2'],
    ['图1 模型结构示意图', 'figureCaption'],
    ['资料来源：作者自绘', 'captionNote'],
    ['表1 不同方法', 'tableCaption'],
    ['MAE', 'tableText'],
    ['注：***', 'captionNote'],
    ['数据来源：交通运输部', 'captionNote'],
    ['3 结论', 'h1'],
    ['参考文献', 'h1'],
    ['[1] Hochreiter', 'reference'],
    ['[3] Vaswani', 'reference'],
    ['致谢', 'h1'],
    ['说明：以上结果', 'body'],
    ['感谢国家', 'body'],
  ],
  'messy-en.docx': [
    ['Spatio-Temporal Attention', 'title'],
    ['San Zhang', 'author'],
    ['School of Computer Science', 'affiliation'],
    ['Abstract', 'abstractHead'],
    ['Traffic forecasting is', 'abstract'],
    ['Keywords:', 'keywords'],
    ['1. Introduction', 'h1'],
    ['2. Related Work', 'h1'],
    ['2.1 Statistical', 'h2'],
    ['Table 1.', 'tableCaption'],
    ['Note. MAE', 'captionNote'],
    ['3. Conclusions', 'h1'],
    ['References', 'h1'],
    ['Hochreiter, S.', 'reference'],
    ['Vaswani, A.', 'reference'],
  ],
};

for (const name of Object.keys(EXPECT)) {
  console.log(`\n── ${name}`);
  const data = new Uint8Array(readFileSync(`${root}fixtures/${name}`));
  const r = await analyze(data);
  const ps = paras(r.blocks);
  for (const p of ps) {
    if (p.empty) continue;
    console.log(`     ${p.auto.padEnd(14)} ${textOf(p).slice(0, 36).padEnd(38)} ${p.why}`);
  }
  for (const [prefix, role] of EXPECT[name]) {
    const hit = ps.find((p) => textOf(p).replace(/^[\s　]+/, '').startsWith(prefix));
    check(!!hit && hit.auto === role, `「${prefix}」→ ${role}${hit && hit.auto !== role ? `（实际 ${hit.auto}）` : hit ? '' : '（没找到）'}`);
  }
  if (name === 'messy-cn.docx') {
    check(ps.some((p) => p.runs.some((x) => x.k === 'math')), '公式转成了 MathML');
    check(ps.some((p) => p.runs.some((x) => x.k === 'img')), '图片进了模型');
    check(r.stats.cjkRatio > 0.5, `中文稿 cjkRatio=${r.stats.cjkRatio}`);
  } else {
    check(r.stats.cjkRatio < 0.2, `英文稿 cjkRatio=${r.stats.cjkRatio}`);
  }

  for (const preset of LAYOUT_PRESETS) {
    const out = await format(data, preset, {});
    const zip = await JSZip.loadAsync(out.docx);
    const doc = await zip.file('word/document.xml')!.async('string');
    const sty = await zip.file('word/styles.xml')!.async('string');
    const bad = wellFormed(doc) ?? wellFormed(sty);
    check(!bad, `${preset.name}：XML 良构${bad ? ` —— ${bad}` : ''}（排了 ${out.stats.styled} 段，删空行 ${out.stats.removedEmpty}，去段首空白 ${out.stats.trimmed}）`);
    check(!/<w:rFonts\b[^>]*w:ascii="Arial"/.test(doc), `${preset.name}：正文里的直接字体已清掉`);
    check(!/<w:t(?: [^>]*)?>[\u3000]/.test(doc), `${preset.name}：段首全角空格已删掉`);
    check(!doc.includes('w:val="TableGrid"'), `${preset.name}：表格样式已换掉`);
    check(sty.includes('w:styleId="TWBody"'), `${preset.name}：写入了 TW 正文样式`);
    const refInd = /w:styleId="TWReference"[\s\S]*?(<w:ind [^>]*>)/.exec(sty)?.[1] ?? '';
    if (preset.styles.reference.hangingChars > 0) {
      // Word 的实际左缩进 = leftChars + hangingChars：leftChars 也写成悬挂量，整段会右移一截
      check(/w:leftChars="0"/.test(refInd) && /w:hangingChars="[1-9]\d*"/.test(refInd),
        `${preset.name}：参考文献悬挂缩进 leftChars=0（第一行顶格）`, refInd);
    }
    const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
    check((rels.match(/relationships\/styles"/g) ?? []).length === 1, `${preset.name}：styles.xml 登记了一次（Word 才会读它）`);
    writeFileSync(`${outDir}${name.replace('.docx', '')}-${preset.id}.docx`, out.docx);
  }

  // 章节编号：原本有编号的「自动」不动；「统一重新编号」去掉旧编号换新的；参考文献、致谢不编
  if (name === 'messy-cn.docx') {
    const headText = async (headings: LayoutProfile['headings']) => {
      const out = await format(data, { ...LAYOUT_PRESETS[0], headings }, {});
      const doc = await docXml(out.docx);
      return [...doc.matchAll(/<w:p\b(?:(?!<\/w:p>)[\s\S])*?w:val="Heading[1-4]"[\s\S]*?<\/w:p>/g)]
        .map((m) => [...m[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((t) => t[1]).join(''));
    };
    const kept = await headText({ mode: 'auto', style: 'chapterCn', base: 'top', start: 1 });
    check(kept.includes('1 引言') && kept.includes('1.1 研究背景'), '章节编号「自动」：原本有编号就不动', kept.join(' | '));
    const re = await headText({ mode: 'renumber', style: 'chapterCn', base: 'top', start: 1 });
    check(re.includes('第一章　引言') && re.includes('1.1 研究背景') && re.includes('第二章　研究方法')
      && re.includes('2.1 模型结构') && re.includes('第三章　结论'), '章节编号「重新编号」：旧编号换成第一章 / 1.1', re.join(' | '));
    check(re.includes('参考文献') && re.includes('致谢'), '参考文献、致谢不编号', re.join(' | '));
  }

  // 包里有 styles.xml 却没在 document.xml.rels 里登记（render 包以前的产物就是这样）：
  // Word 不读它，排版清掉直接格式之后整篇无格式。导出时必须补上登记
  {
    const z = await JSZip.loadAsync(data);
    const rels = await z.file('word/_rels/document.xml.rels')!.async('string');
    z.file('word/_rels/document.xml.rels', rels.replace(/<Relationship\b[^>]*relationships\/styles"[^>]*\/>/g, ''));
    const orphan = new Uint8Array(await z.generateAsync({ type: 'uint8array' }));
    const out = await format(orphan, LAYOUT_PRESETS[0], {});
    const fixed = await (await JSZip.loadAsync(out.docx)).file('word/_rels/document.xml.rels')!.async('string');
    check((fixed.match(/relationships\/styles"/g) ?? []).length === 1, 'styles.xml 没登记的文档：导出时补上登记');
  }

  // 英文词之间的破折号后面补零宽空格（WPS 不在 – 后换行，两端对齐时整行空隙拉大）；
  // 数字区间不补，「保持原样」的段落不补
  if (name === 'messy-en.docx') {
    const z = await JSZip.loadAsync(data);
    const src = (await z.file('word/document.xml')!.async('string'))
      .replace('spatial and temporal correlations', 'spatial–temporal correlations')
      .replace('Early work treated each', 'Early work—treated each');
    z.file('word/document.xml', src);
    const dashed = new Uint8Array(await z.generateAsync({ type: 'uint8array' }));
    const kept = (await analyze(dashed)).blocks.find((b) => b.k === 'p' && textOf(b).startsWith('Early work'))!;
    const doc = await docXml((await format(dashed, LAYOUT_PRESETS[0], { [kept.id]: 'keep' })).docx);
    check(doc.includes('spatial–​temporal'), '英文词之间的 – 后面补了零宽空格');
    check(doc.includes('1735–1780') && !doc.includes('1735–​'), '数字区间的 – 不补');
    check(doc.includes('Early work—treated'), '「保持原样」的段落不补');
  }

  // 两行表头（首列纵向合并 + 分组标题横跨三列）、比版心宽的表：
  // 表头认两行、栏目线画在第二行下面、分组标题下面有短线；按比例缩到版心；单元格对齐照原文
  if (name === 'messy-en.docx') {
    const cell = (text: string, pr = '', jc = 'center') => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${pr}</w:tcPr>`
      + `<w:p><w:pPr><w:jc w:val="${jc}"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
    const tbl = '<w:tbl><w:tblPr><w:tblW w:w="12000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>'
      + `<w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(4)}</w:tblGrid>`
      + `<w:tr>${cell('VarHead', '<w:vMerge w:val="restart"/>')}${cell('GroupHead', '<w:gridSpan w:val="3"/>')}</w:tr>`
      + `<w:tr>${cell('', '<w:vMerge/>')}${cell('SubA')}${cell('SubB')}${cell('SubC')}</w:tr>`
      + `<w:tr>${cell('RowName', '', 'left')}${cell('Num1')}${cell('Num2')}${cell('Num3')}</w:tr></w:tbl><w:p/>`;
    const z = await JSZip.loadAsync(data);
    const src = await z.file('word/document.xml')!.async('string');
    const at = src.search(/<w:p\b(?:(?!<w:p\b)[\s\S])*?Our model achieves/);
    z.file('word/document.xml', src.slice(0, at) + tbl + src.slice(at));
    const wide = new Uint8Array(await z.generateAsync({ type: 'uint8array' }));

    const tbls = (await analyze(wide)).blocks.filter((b): b is LayoutTable => b.k === 'tbl');
    const mine = tbls.find((t) => t.cols?.length === 4)!;
    check(mine?.rows.filter((r) => r.header).length === 2, '分组表头：表头认两行（首列纵跨两行）', String(mine?.rows.map((r) => r.header ?? 0)));
    check(tbls.filter((t) => t !== mine).every((t) => t.rows.filter((r) => r.header).length === 1), '普通表格：表头仍是第一行');

    const preset = LAYOUT_PRESETS[0];
    const tableOf = async (p: LayoutProfile) => {
      const doc = await docXml((await format(wide, p, {})).docx);
      return /<w:tbl>(?:(?!<\/w:tbl>)[\s\S])*?GroupHead[\s\S]*?<\/w:tbl>/.exec(doc)![0];
    };
    const t = await tableOf(preset);
    const rows = [...t.matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/g)].map((m) => m[0]);
    const cells = (r: string) => [...r.matchAll(/<w:tc>[\s\S]*?<\/w:tc>/g)].map((m) => m[0]);
    const ruled = (c: string) => /<w:bottom w:val="single"/.test(c);
    check(cells(rows[1]).every(ruled), '栏目线画在表头第二行下面（含纵向合并的那格）');
    check(ruled(cells(rows[0])[1]) && !ruled(cells(rows[0])[0]), '分组标题下面有短线，纵向合并格中间不画线');
    check(!cells(rows[2]).some(ruled), '正文行不画栏目线');
    const pg = preset.page;
    const avail = Math.round(((PAPER_CM[pg.paper][0] - pg.marginLeftCm - pg.marginRightCm) / 2.54) * 1440);
    const grid = [...t.matchAll(/<w:gridCol w:w="(\d+)"/g)].map((m) => Number(m[1]));
    const sum = grid.reduce((a, w) => a + w, 0);
    check(sum === avail && t.includes(`<w:tblW w:w="${avail}"`),
      `超宽表格缩到版心：列宽之和 ${sum} = 版心 ${avail}`);
    check(new RegExp(`<w:tcW w:w="${Math.round(3000 * avail / 12000)}"`).test(cells(rows[2])[1]), '单元格宽度按同一比例缩');
    check(/<w:jc w:val="center"\/>/.test(cells(rows[2])[1]) && /<w:jc w:val="left"\/>/.test(cells(rows[2])[0]), '单元格保留原文对齐（数字居中、首列左对齐）');

    const off = await tableOf({ ...preset, table: { ...preset.table, keepCellAlign: false, fitWidth: false } });
    const offRows = [...off.matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/g)].map((m) => m[0]);
    check(!/<w:jc /.test(cells(offRows[2])[1]), '关掉「保留原文对齐」：单元格对齐交给表格文字样式');
    check([...off.matchAll(/<w:gridCol w:w="(\d+)"/g)].every((m) => m[1] === '3000'), '关掉「缩到版心」：列宽不变');

    const kept = await tableOf({ ...preset, table: { ...preset.table, mode: 'keep', fitWidth: false } });
    check(kept.includes('<w:tblPr><w:tblW w:w="12000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>')
      && kept.includes('<w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:gridSpan w:val="3"/></w:tcPr>'),
      '「保持原表格边框」且不缩：表格、单元格属性逐字节不变');

    // ── 表格编辑器：原文件边框、按用户画的格线导出
    const grid0 = tbls.find((t) => t !== mine && !t.nested)!;
    const all = (r: TableRules) => [...r.h.flat(), ...r.v.flat()];
    check(all(mine.borders!).every((x) => x === 0), '原文件边框：没写边框、没套样式的表全是 0');
    check(all(grid0.borders!).some((x) => x === 0.5) && grid0.borders!.v[0][0] === 0.5,
      '原文件边框：表格样式（网格型）里的框线读得出来', JSON.stringify(grid0.borders?.v[0]));
    const shape = tableShape(mine.rows, mine.cols!.length);
    const gs = ruleGroups(shape);
    check(gs.some((g) => g.dir === 'h' && g.at === 0 && g.from === 1 && g.to === 4)
      && gs.filter((g) => g.dir === 'h' && g.at === 1).length === 3 && !hExists(shape, 1, 0),
      '线组：分组标题的顶线三段绑成一组，下面对着三个小格的分开；纵向合并格内部没有线');

    // 只在表头下画 1 磅的线 + 分组标题下 0.5 磅，左边框 1.5 磅
    const want = emptyRules(shape);
    want.h[2] = [1, 1, 1, 1];
    want.h[1] = [0, 0.5, 0.5, 0.5];
    for (const row of want.v) row[0] = 1.5;
    const drawn = await docXml((await format(wide, preset, {}, {}, {}, { [mine.id]: { rules: want, cols: null, sizePt: null, width: null } })).docx);
    const dt = /<w:tbl>(?:(?!<\/w:tbl>)[\s\S])*?GroupHead[\s\S]*?<\/w:tbl>/.exec(drawn)![0];
    const dRows = [...dt.matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/g)].map((m) => cells(m[0]));
    const b = (c: string, side: string) => new RegExp(`<w:${side} w:val="single" w:sz="(\\d+)"`).exec(c)?.[1] ?? '0';
    check(/<w:tblBorders><w:top w:val="nil"\/>/.test(dt) && !/w:val="TableGrid"/.test(dt), '画过线的表：表格级边框清空，全按单元格写');
    check(b(dRows[1][0], 'bottom') === '8' && b(dRows[0][0], 'bottom') === '0' && b(dRows[0][0], 'left') === '12',
      '纵向合并：下边线写在最后一格，左边线每格都写', `${b(dRows[1][0], 'bottom')} ${b(dRows[0][0], 'left')}`);
    check(b(dRows[0][1], 'bottom') === '4' && dRows[1].slice(1).every((c) => b(c, 'bottom') === '8'),
      '分组标题下 0.5 磅、表头下 1 磅照画');
    check(dRows[2].every((c) => b(c, 'bottom') === '0' && !/<w:bottom w:val="single"/.test(c)), '没画的线不出现');

    // 粗细不一的边：分组标题（横跨三列）下面只画第一段 → 它自己的下边不写，由下面那格画
    const mixed = emptyRules(shape);
    mixed.h[1] = [0, 1, 0, 0];
    const mt = await docXml((await format(wide, preset, {}, {}, {}, { [mine.id]: { rules: mixed, cols: null, sizePt: null, width: null } })).docx);
    const mRows = [.../<w:tbl>(?:(?!<\/w:tbl>)[\s\S])*?GroupHead[\s\S]*?<\/w:tbl>/.exec(mt)![0]
      .matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/g)].map((m) => cells(m[0]));
    check(!/<w:bottom /.test(mRows[0][1]) && b(mRows[1][1], 'top') === '8' && /<w:top w:val="nil"\/>/.test(mRows[1][2]),
      '一条边上粗细不一：这条边不写，交给对面的格子');

    // 形状对不上（少一行）的不收，按模板的三线表排
    const bad = { h: want.h.slice(1), v: want.v };
    const bt = await docXml((await format(wide, preset, {}, {}, {}, { [mine.id]: { rules: bad, cols: null }, 999: { rules: want, cols: null, sizePt: null, width: null } })).docx);
    check(!/<w:left w:val="single" w:sz="12"/.test(bt) && /<w:tblBorders><w:top w:val="single"/.test(bt),
      '格线形状不对、表格序号不存在：不收，按模板排');

    // 列宽：第一列加宽、第二列让出来，总宽不变；每格 tcW = 它跨的几列之和；再按版心缩
    const colDoc = await docXml((await format(wide, { ...preset, table: { ...preset.table, fitWidth: false } }, {}, {}, {},
      { [mine.id]: { rules: null, cols: [4500, 1500, 3000, 3000], sizePt: null, width: null } })).docx);
    const ct = /<w:tbl>(?:(?!<\/w:tbl>)[\s\S])*?GroupHead[\s\S]*?<\/w:tbl>/.exec(colDoc)![0];
    const cRows = [...ct.matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/g)].map((m) => cells(m[0]));
    const tcw = (c: string) => /<w:tcW w:w="(\d+)"/.exec(c)?.[1];
    check([...ct.matchAll(/<w:gridCol w:w="(\d+)"/g)].map((m) => m[1]).join() === '4500,1500,3000,3000',
      '调列宽：gridCol 换成调过的宽度');
    check(tcw(cRows[0][0]) === '4500' && tcw(cRows[0][1]) === '7500' && tcw(cRows[2][1]) === '1500',
      '调列宽：每格 tcW 是它跨的几列之和（分组标题 = 后三列）', `${tcw(cRows[0][0])} ${tcw(cRows[0][1])} ${tcw(cRows[2][1])}`);
    check(/<w:tblBorders><w:top w:val="single"/.test(ct), '只调列宽：边框照模板排');
    const fitted = await docXml((await format(wide, preset, {}, {}, {},
      { [mine.id]: { rules: null, cols: [4500, 1500, 3000, 3000], sizePt: null, width: null } })).docx);
    const fg = [.../<w:tbl>(?:(?!<\/w:tbl>)[\s\S])*?GroupHead[\s\S]*?<\/w:tbl>/.exec(fitted)![0]
      .matchAll(/<w:gridCol w:w="(\d+)"/g)].map((m) => Number(m[1]));
    check(fg.reduce((a, w) => a + w, 0) === avail && Math.abs(fg[0] / fg[1] - 3) < 0.01, '调过的列宽再按版心缩，比例不变');
    check(normalizeCols([1, 2, 3], [3000, 3000, 3000, 3000]) === null && normalizeCols([10, 0, 1, 1], [3000, 3000, 3000, 3000]) === null
      && normalizeCols([1, 1, 1, 1], [3000, 3000, 3000, 3000])!.join() === '3000,3000,3000,3000',
      '列宽校验：列数不对、有 0 的不收；按原表总宽归一');

    // 单张表的字号：生成基于表格文字的变体样式，只有这张表的段落用它；排第二遍不重复建样式
    const sizedOut = await format(wide, preset, {}, {}, {}, { [mine.id]: { rules: null, cols: null, sizePt: 9, width: null } });
    const sz = await JSZip.loadAsync(sizedOut.docx);
    const sty = await sz.file('word/styles.xml')!.async('string');
    const sdoc = await sz.file('word/document.xml')!.async('string');
    const variant = /<w:style [^>]*w:styleId="TWTableText9pt"[\s\S]*?<\/w:style>/.exec(sty)?.[0] ?? '';
    check(/<w:basedOn w:val="TWTableText"\/>/.test(variant) && /<w:sz w:val="18"\/>/.test(variant),
      '单表字号：生成「TW 表格文字 9pt」样式，基于表格文字、只改字号');
    const st = /<w:tbl>(?:(?!<\/w:tbl>)[\s\S])*?GroupHead[\s\S]*?<\/w:tbl>/.exec(sdoc)![0];
    check((st.match(/w:val="TWTableText9pt"/g) ?? []).length === 10 && !/w:val="TWTableText"/.test(st)
      && /w:val="TWTableText"/.test(sdoc.replace(st, '')), '单表字号：只有这张表的 10 个段落换成 9pt 样式，别的表不变');
    const again = await format(sizedOut.docx, preset, {}, {}, {}, { [mine.id]: { rules: null, cols: null, sizePt: 9, width: null } });
    const sty2 = await (await JSZip.loadAsync(again.docx)).file('word/styles.xml')!.async('string');
    check((sty2.match(/w:styleId="TWTableText9pt"/g) ?? []).length === 1, '单表字号：同一篇排第二遍，变体样式不重复');
    const same = await docXml((await format(wide, preset, {}, {}, {},
      { [mine.id]: { rules: null, cols: null, sizePt: preset.styles.tableText.sizePt, width: null } })).docx);
    check(!/TWTableText\d/.test(same), '单表字号和模板一样：不建变体样式');

    // 整表宽度：全局「全部铺满版心」把窄表拉宽；单表 'fill' / 指定宽度；指定的比版心宽时（开着缩到版心）不超过版心
    const gridSum = (doc: string, needle: RegExp) => {
      const tb = [...doc.matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/g)].map((m) => m[0]).find((x) => needle.test(x))!;
      return [...tb.matchAll(/<w:gridCol w:w="(\d+)"/g)].reduce((a, m) => a + Number(m[1]), 0);
    };
    const narrow = /ARIMA/;
    // Elsevier 的版心 16 cm，比样例里那张普通表（8640 twip）宽
    const els = LAYOUT_PRESETS.find((x) => x.id === 'elsevier')!;
    const elsW = Math.round(((PAPER_CM[els.page.paper][0] - els.page.marginLeftCm - els.page.marginRightCm) / 2.54) * 1440);
    const narrowSum = grid0.cols!.reduce((a, w) => a + w, 0);
    check(narrowSum < elsW - 100, `样例里的普通表比版心窄（${narrowSum} < ${elsW}）`);
    const filled = await docXml((await format(wide, { ...els, table: { ...els.table, fillWidth: true } }, {})).docx);
    check(gridSum(filled, narrow) === elsW && gridSum(filled, /GroupHead/) === elsW, '全部铺满版心：窄表拉宽、宽表缩窄，都等于版心');
    const one = { rules: null, cols: null, sizePt: null };
    const perTable = await docXml((await format(wide, els, {}, {}, {}, {
      [grid0.id]: { ...one, width: 'fill' }, [mine.id]: { ...one, width: 5000 },
    })).docx);
    check(gridSum(perTable, narrow) === elsW && gridSum(perTable, /GroupHead/) === 5000, '单表宽度：铺满版心 / 指定 5000 twip');
    const tooWide = await docXml((await format(wide, els, {}, {}, {}, { [grid0.id]: { ...one, width: 20000 } })).docx);
    check(gridSum(tooWide, narrow) === elsW, '单表宽度比版心宽、开着缩到版心：不超过版心');
    const plain = await docXml((await format(wide, els, {})).docx);
    check(gridSum(plain, narrow) === narrowSum, '默认（超宽的缩到版心）：窄表宽度不变');
  }

  // 页码、行号：只在页面设置里开了才动分节符；纸张不统一时页面尺寸照旧
  if (name === 'messy-en.docx') {
    const z = await JSZip.loadAsync(data);
    const src = await z.file('word/document.xml')!.async('string');
    const sect0 = /<w:sectPr\b[\s\S]*?<\/w:sectPr>/.exec(src)![0];
    // 原来带着默认页脚、首页页脚和行号
    const withOld = sect0.replace(/(<w:sectPr\b[^>]*>)/,
      '$1<w:footerReference w:type="default" r:id="rIdOldFoot"/><w:footerReference w:type="first" r:id="rIdFirstFoot"/>')
      .replace('</w:sectPr>', '<w:lnNumType w:countBy="1"/></w:sectPr>');
    z.file('word/document.xml', src.replace(sect0, withOld));
    const marked = new Uint8Array(await z.generateAsync({ type: 'uint8array' }));
    const base = LAYOUT_PRESETS.find((x) => x.id === 'elsevier')!;
    const page = (pn: Partial<LayoutProfile['page']['pageNumber']>, ln: Partial<LayoutProfile['page']['lineNumbers']>, apply = false) =>
      ({ ...base, page: { ...base.page, apply, pageNumber: { ...base.page.pageNumber, ...pn }, lineNumbers: { ...base.page.lineNumbers, ...ln } } });

    const out = await format(marked, page({ mode: 'add', style: 'cnTotal', align: 'right', start: 3 }, { mode: 'continuous', countBy: 5 }), {});
    const oz = await JSZip.loadAsync(out.docx);
    const doc = await oz.file('word/document.xml')!.async('string');
    const rels = await oz.file('word/_rels/document.xml.rels')!.async('string');
    const ct = await oz.file('[Content_Types].xml')!.async('string');
    const foot = await oz.file('word/footerTW.xml')?.async('string') ?? '';
    const sect = /<w:sectPr\b[\s\S]*?<\/w:sectPr>/.exec(doc)![0];
    const rid = /Id="([^"]+)"[^>]*Target="footerTW\.xml"/.exec(rels)?.[1];
    check(!!rid && ct.includes('PartName="/word/footerTW.xml"') && /PAGE /.test(foot) && /NUMPAGES/.test(foot)
      && foot.includes('第 ') && /<w:jc w:val="right"\/>/.test(foot), '页码：生成页码页脚（第 X 页 共 N 页、右侧）并登记');
    check(sect.includes(`<w:footerReference w:type="default" r:id="${rid}"/>`) && !sect.includes('rIdOldFoot')
      && sect.includes('r:id="rIdFirstFoot"'), '页码：默认页脚换成页码页脚，首页页脚不动');
    check(/<w:pgNumType w:start="3"\/>/.test(sect), '页码：第一节从 3 开始编');
    check(/<w:lnNumType w:countBy="5" w:distance="283" w:restart="continuous"\/>/.test(sect)
      && (sect.match(/<w:lnNumType/g) ?? []).length === 1, '行号：全文连续、每 5 行标一个，原来的行号换掉');
    check(sect.includes(/<w:pgSz\b[^>]*>/.exec(sect0)![0]), '纸张不统一时：页码、行号照加，页面尺寸不动');
    check(sect.indexOf('<w:footerReference') < sect.indexOf('<w:pgSz'), '分节符子元素顺序：页脚引用在最前');

    const twice = await JSZip.loadAsync((await format(out.docx, page({ mode: 'add' }, {}), {})).docx);
    const rels2 = await twice.file('word/_rels/document.xml.rels')!.async('string');
    const ct2 = await twice.file('[Content_Types].xml')!.async('string');
    check((rels2.match(/footerTW\.xml/g) ?? []).length === 1 && (ct2.match(/footerTW\.xml/g) ?? []).length === 1,
      '页码：同一篇排第二遍，页脚不重复登记');

    const off = await docXml((await format(marked, page({}, { mode: 'off' }), {})).docx);
    check(!/<w:lnNumType/.test(off) && off.includes('rIdOldFoot'), '行号「去掉」：删掉原有行号，页脚不动');
    const kept = await docXml((await format(marked, page({}, {}), {})).docx);
    check(kept.includes(withOld), '页码、行号都「不改」且纸张不统一：分节符逐字节不变');
  }

  // 用户改角色：把第一段改成「保持原样」，它必须一个字节都不变
  const first = ps.find((p) => !p.empty)!;
  const kept = await format(data, LAYOUT_PRESETS[0], { [first.id]: 'keep' });
  const zipIn = await JSZip.loadAsync(data);
  const zipOut = await JSZip.loadAsync(kept.docx);
  const firstIn = /<w:p[ >][\s\S]*?<\/w:p>/.exec(await zipIn.file('word/document.xml')!.async('string'))![0];
  const docOut = await zipOut.file('word/document.xml')!.async('string');
  check(docOut.includes(firstIn), '「保持原样」的段落逐字节不变');

  if (name === 'messy-cn.docx') await numberingChecks(data, r.blocks);
}

/** 段落 XML（含某个片段的第一段）与它的可见文字 */
function paraWith(doc: string, needle: string): string {
  return [...doc.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map((m) => m[0]).find((p) => p.includes(needle)) ?? '';
}
function visible(p: string): string {
  // run 里的 <w:tab/> 记成 \t（参考文献序号后面、公式编号前面都是它）
  return [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:tab\/>/g)].map((m) => m[1] ?? '\t').join('')
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&');
}

async function docXml(bytes: Uint8Array): Promise<string> {
  return (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
}

/** 公式编号（行内公式 / 显示公式两种写法）、参考文献改序号、换引用格式 */
async function numberingChecks(data: Uint8Array, blocks: LayoutBlock[]): Promise<void> {
  console.log('\n── 公式编号与参考文献');
  const base = LAYOUT_PRESETS.find((x) => x.id === 'cnThesis')!;
  const with_ = (
    eq: LayoutProfile['equation']['numbering'],
    refs: Pick<LayoutProfile['references'], 'style' | 'numbering'> & Partial<LayoutProfile['references']>,
  ): LayoutProfile => ({
    ...structuredClone(base), equation: { align: 'center', numbering: eq },
    references: { citeBracket: 'keep', citeSup: 'keep', ...refs },
  });
  const auto = (p: LayoutPara) => p.auto;
  const eqId = [...equationLabels(blocks, auto, 'chapterDot').keys()][0];
  const label = equationLabels(blocks, auto, 'chapterDot').get(eqId);
  check(!!label, `认出了可编号的公式段（预期编号 ${label}）`);

  const out = await format(data, with_('chapterDot', { style: 'keep', numbering: 'dot' }), {});
  const doc = await docXml(out.docx);
  check(!wellFormed(doc), '编号后 XML 良构');
  const eq = paraWith(doc, '<m:oMath');
  check(eq.includes('<w:tab w:val="center"') && eq.includes('<w:tab w:val="right"'), '公式段：居中 + 右对齐两个制表位');
  check(visible(eq).endsWith(label!), `公式段：编号 ${label} 在行末（实际「${visible(eq)}」）`);
  check(!visible(eq).includes('(1)'), '公式段：旧编号 (1) 去掉了');
  check(eq.includes('<w:jc w:val="left"/>'), '公式段：段落左对齐（位置交给制表位）');

  const r1 = visible(paraWith(doc, 'Hochreiter'));
  // 悬挂缩进时序号后面是 Tab（Word 里跳到悬挂位置，首行正文和第二行对齐）
  check(r1.startsWith('1.\tHochreiter'), `参考文献改序号：「[1] 」→「1.⇥」（实际「${JSON.stringify(r1.slice(0, 20))}」）`);
  const r3 = visible(paraWith(doc, 'Vaswani'));
  check(/^3\.\tVaswani/.test(r3), `第 3 条序号跟着排（实际「${JSON.stringify(r3.slice(0, 20))}」）`);
  writeFileSync(`${outDir}messy-cn-numbered.docx`, out.docx);

  // 显示公式（m:oMathPara）要拆成行内公式，编号才推得到右边
  const zip = await JSZip.loadAsync(data);
  const src = await zip.file('word/document.xml')!.async('string');
  const wrapped = src.replace(/<m:oMath\b[\s\S]*?<\/m:oMath>/, (m) => `<m:oMathPara>${m}</m:oMathPara>`);
  check(wrapped !== src, '造了一份显示公式的样例');
  zip.file('word/document.xml', wrapped);
  const data2 = new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
  const doc2 = await docXml((await format(data2, with_('seq', { style: 'keep', numbering: 'keep' }), {})).docx);
  const eq2 = paraWith(doc2, '<m:oMath');
  check(!eq2.includes('<m:oMathPara') && visible(eq2).endsWith('(1)'), '显示公式拆成行内公式并编号 (1)');
  check(!wellFormed(doc2), '显示公式样例 XML 良构');

  // 换引用格式：第一条换成服务端拼好的 APA，其余没给文字的保持原文，只改序号
  const ids = referenceIds(blocks, auto);
  const apa = 'Hochreiter, S., & Schmidhuber, J. (1997). Long short-term memory. Neural Computation, 9(8), 1735-1780.';
  const out3 = await format(data, with_('none', { style: 'apa', numbering: 'bracket' }), {}, { [ids[0]]: apa });
  const doc3 = await docXml(out3.docx);
  check(visible(paraWith(doc3, 'Hochreiter')) === `[1]\t${apa}`, '换格式：第一条换成 APA 并加 [1]');
  check(/^\[3\]\tVaswani/.test(visible(paraWith(doc3, 'Vaswani'))), '没拿到转换结果的条目保持原文、序号照排');
  // 没有悬挂缩进的方案：序号后面照旧是空格
  const flat = with_('none', { style: 'keep', numbering: 'dot' });
  flat.styles.reference = { ...flat.styles.reference, hangingChars: 0 };
  const r1Flat = visible(paraWith(await docXml((await format(data, flat, {})).docx), 'Hochreiter'));
  check(r1Flat.startsWith('1. Hochreiter'), `不悬挂时序号后面是空格（实际「${JSON.stringify(r1Flat.slice(0, 20))}」）`);
  check(!wellFormed(doc3), '换格式后 XML 良构');
  writeFileSync(`${outDir}messy-cn-apa.docx`, out3.docx);

  // 正文引用标号：往正文里塞一处 [1][3][2]，导出时按「标准格式 + 上标」改写
  const zipC = await JSZip.loadAsync(data);
  const srcC = await zipC.file('word/document.xml')!.async('string');
  const citedSrc = srcC.replace('虑引入外部因素', '虑引入外部因素[1][3][2]');
  check(citedSrc !== srcC, '造了一份正文带标号的样例');
  zipC.file('word/document.xml', citedSrc);
  const dataC = new Uint8Array(await zipC.generateAsync({ type: 'uint8array' }));
  const refsKeep = { style: 'keep', numbering: 'keep' } as const;
  const docC = await docXml((await format(dataC, with_('none',
    { ...refsKeep, citeBracket: 'standard', citeSup: 'on' }), {})).docx);
  const pC = paraWith(docC, '外部因素');
  check(visible(pC).includes('外部因素[1-3]'), `标号改成标准格式 [1-3]（实际「${visible(pC).slice(visible(pC).indexOf('外部因素'), visible(pC).indexOf('外部因素') + 14)}」）`);
  check(/<w:vertAlign w:val="superscript"\/>[\s\S]{0,120}\[1-3\]/.test(pC), '标号排成了上标');
  check(!wellFormed(docC), '改标号后 XML 良构');
  const docK = await docXml((await format(dataC, with_('none',
    { ...refsKeep, citeBracket: 'keep', citeSup: 'keep' }), {})).docx);
  check(visible(paraWith(docK, '外部因素')).includes('外部因素[1][3][2]'), '「保持原样」时标号不动');
  const docS = await docXml((await format(dataC, with_('none',
    { ...refsKeep, citeBracket: 'separate', citeSup: 'keep' }), {})).docx);
  check(visible(paraWith(docS, '外部因素')).includes('外部因素[1][2][3]'), '逐个标注：按编号升序 [1][2][3]');
  // 标蓝 / 高亮：标号文字不动，只加颜色或荧光笔；其余正文不受影响
  for (const [mark, tag, label] of [['blue', '<w:color w:val="0000FF"/>', '标蓝'], ['magenta', '<w:color w:val="EC008C"/>', '标品红'],
    ['highlight', '<w:highlight w:val="yellow"/>', '高亮']] as const) {
    const docM = await docXml((await format(dataC, with_('none',
      { ...refsKeep, citeBracket: 'keep', citeSup: 'keep', citeMark: mark }), {})).docx);
    const pM = paraWith(docM, '外部因素');
    const runs = [...pM.matchAll(/<w:r>(?:(?!<\/w:r>)[\s\S])*?<\/w:r>/g)].map((m) => m[0]);
    // 只加格式、不改字：标号可能仍分在几个 run 里，每个都要标上
    const citeRuns = runs.filter((r) => /<w:t(?: [^>]*)?>[^<]*[[\]\d]/.test(r));
    check(visible(pM).includes('外部因素[1][3][2]') && citeRuns.length > 0 && citeRuns.every((r) => r.includes(tag)),
      `正文标号${label}`, citeRuns.join(' | ').slice(0, 300));
    // 标号和前后正文在同一个 run 里（这份样例就是）：加了格式的 run 里只能是标号本身，
    // 不能把「虑引入外部因素」一起染上 —— 以前只比 run 的个数，整段变色也能通过
    const markedText = runs.filter((r) => r.includes(tag)).map(visible);
    check(markedText.length > 0 && markedText.every((t) => /^[[\]\d,，、\-–\s]+$/.test(t)),
      `只有标号${label}，正文文字不变色`, JSON.stringify(markedText).slice(0, 200));
    check(visible(pM).includes('虑引入外部因素[1][3][2]'), `${label}后正文一个字没少`);
    check(!wellFormed(docM), `${label}后 XML 良构`);
  }

  // 每一行都带一份全框线的 tblPrEx（Word / WPS 存出来的论文常见）：它压过 tblPr，
  // 三线表只改 tblPr 的话导出照样是网格。这里要求行级的边框一并清掉
  const zipT = await JSZip.loadAsync(data);
  const srcT = await zipT.file('word/document.xml')!.async('string');
  const grid = '<w:tblPrEx><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
    + '<w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
    + '<w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
    + '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders>'
    + '<w:tblCellMar><w:left w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPrEx>';
  const withEx = srcT.replace(/<w:tr(\s[^>]*)?>/g, (m) => m + grid);
  check(withEx.split('<w:tblPrEx>').length > 2, '造了一份每行都带全框线 tblPrEx 的样例');
  zipT.file('word/document.xml', withEx);
  const docT = await docXml((await format(new Uint8Array(await zipT.generateAsync({ type: 'uint8array' })),
    with_('none', refsKeep), {})).docx);
  const exLeft = docT.match(/<w:tblPrEx>[\s\S]*?<\/w:tblPrEx>/g) ?? [];
  check(exLeft.every((e) => !e.includes('<w:tblBorders')), `三线表：行级 tblPrEx 里的框线清掉了（剩 ${exLeft.length} 个 tblPrEx）`);
  check(exLeft.length > 0 && exLeft.every((e) => e.includes('<w:tblCellMar')), 'tblPrEx 里和边框无关的设置（单元格边距）照留');
  check(!wellFormed(docT), '清 tblPrEx 后 XML 良构');

  // 标号是交叉引用域（文献综述导出的「带交叉引用」版就是这样）：写法、上标不动域，但标蓝 / 高亮要标上，域完好
  const { docx: xrefC } = await convert(dataC, 'renumber');
  const docF = await docXml((await format(new Uint8Array(xrefC), with_('none',
    { ...refsKeep, citeBracket: 'keep', citeSup: 'keep', citeMark: 'blue' }), {})).docx);
  const pF = paraWith(docF, '外部因素');
  const fieldRuns = [...pF.matchAll(/<w:r>(?:(?!<\/w:r>)[\s\S])*?<\/w:r>/g)].map((m) => m[0])
    .filter((r) => /REF _Ref|fldChar/.test(r));
  check(fieldRuns.length > 0 && fieldRuns.every((r) => r.includes('<w:color w:val="0000FF"/>')),
    `交叉引用域组成的标号也标蓝（${fieldRuns.length} 个域 run）`);
  check((pF.match(/REF _Ref/g) ?? []).length === 3 && !wellFormed(docF), '标蓝后交叉引用域完好');

  // 条目序号本身是 SEQ 域（交叉引用「标准格式」、文献综述「带交叉引用」版）：改序号 / 换格式都不能删域和书签，
  // 只换域外面的括号；否则 Word 一更新域，编号又冒出来（「[1]⇥1Hu…」），交叉引用也会失去目标
  const { docx: seqC, report: seqRep } = await convert(dataC, 'renumber', { bracket: 'standard' });
  check(seqRep.numbering === 'seq', '造了一份条目序号是 SEQ 域的样例');
  const seqOut = async (refs: Parameters<typeof with_>[1], texts: Record<string, string> = {}) => {
    const d = await docXml((await format(new Uint8Array(seqC), with_('none', refs), {}, texts)).docx);
    return { doc: d, ref: paraWith(d, 'Hochreiter') };
  };
  const dot = await seqOut({ style: 'keep', numbering: 'dot' });
  check(/SEQ /.test(dot.ref) && /<w:bookmarkStart\b[^>]*_Ref/.test(dot.ref), '改序号：SEQ 域与书签都还在');
  check(visible(dot.ref).startsWith('1.\tHochreiter'), `改序号：域外面换成「1.」+ Tab（实际 ${JSON.stringify(visible(dot.ref).slice(0, 16))}）`);
  const refN = (dot.doc.match(/REF _Ref/g) ?? []).length;
  const refSrc = ((await docXml(new Uint8Array(seqC))).match(/REF _Ref/g) ?? []).length;
  check(refN === refSrc && refN > 0 && !wellFormed(dot.doc),
    `改序号后正文交叉引用完好、XML 良构（REF ${refN}/${refSrc} 个，${wellFormed(dot.doc) ?? '良构'}）`);
  const none = await seqOut({ style: 'keep', numbering: 'none' });
  check(/SEQ /.test(none.ref) && visible(none.ref).startsWith('[1]'), '「不要序号」：序号是域时保留（删了交叉引用没目标）');
  const refIds = referenceIds((await analyze(new Uint8Array(seqC))).blocks, (b) => b.auto);
  const swapped = await seqOut({ style: 'apa', numbering: 'bracket' }, { [refIds[0]]: 'Hochreiter, S. (1997). LSTM.' });
  check(/SEQ /.test(swapped.ref) && visible(swapped.ref) === '[1]\tHochreiter, S. (1997). LSTM.'
    && /<w:bookmarkStart\b[^>]*_Ref[\s\S]*SEQ[\s\S]*<w:bookmarkEnd/.test(swapped.ref),
  `换格式：书签仍只包着序号域（实际 ${JSON.stringify(visible(swapped.ref).slice(0, 30))}）`);
}

// ── 章节编号（shared 的 headingLabels，预览与导出共用）：标题都没编号时按样式加上
{
  console.log('\n── 章节编号');
  let id = 0;
  const P = (role: BlockRole, s: string, extra: Partial<LayoutPara> = {}): LayoutPara =>
    ({ k: 'p', id: id++, auto: role, why: '', runs: [{ k: 't', s }], ...extra });
  const review = [P('body', '开头'), P('h2', '预训练模型'), P('body', '正文'), P('h2', '图神经网络'),
    P('h3', '图卷积'), P('h2', '研究述评与展望'), P('h2', '参考文献'), P('reference', '[1] A'), P('h2', '附录A 数据')];
  const labels = (
    list: LayoutPara[], mode: 'auto' | 'renumber', style: LayoutProfile['headings']['style'],
    start = 1, base: LayoutProfile['headings']['base'] = 'top',
  ) => {
    const m = headingLabels(list, (b) => b.auto, { mode, style, base, start });
    return list.filter((b) => m.has(b.id)).map((b) => m.get(b.id)! + (b.runs[0] as { s: string }).s).join(' | ');
  };
  const dec = labels(review, 'auto', 'decimal');
  check(dec === '1 预训练模型 | 2 图神经网络 | 2.1 图卷积 | 3 研究述评与展望',
    `没有编号时自动加上；最高一级（二级标题）当第 1 级，参考文献与之后的附录不编 —— ${dec}`);
  const chap = labels(review, 'auto', 'chapterNum');
  check(chap.startsWith('第1章　预训练模型 | 第2章　图神经网络 | 2.1 图卷积'), `第1章 / 1.1 —— ${chap}`);
  const outline = labels(review, 'auto', 'cnOutline');
  check(outline.startsWith('一、预训练模型 | 二、图神经网络 | （一）图卷积'), `一、/（一）—— ${outline}`);
  const ch3 = labels(review, 'auto', 'chapterNum', 3);
  check(ch3.startsWith('第3章　预训练模型 | 第4章　图神经网络 | 4.1 图卷积'), `只上传了第 3 章：从第3章、3.1 编起 —— ${ch3}`);
  const sec2 = labels(review, 'auto', 'chapterNum', 2, 'h1');
  check(sec2 === '2.1 预训练模型 | 2.2 图神经网络 | 2.2.1 图卷积 | 2.3 研究述评与展望',
    `一章的正文、没有章标题：层级「一级=章」+ 起始章号 2 → 2.1、2.2 —— ${sec2}`);
  const mixed = labels([P('h2', '背景'), P('h2', '方法'), P('h1', '实验'), P('h2', '数据')], 'auto', 'chapterNum', 2, 'h1');
  check(mixed === '2.1 背景 | 2.2 方法 | 第3章　实验 | 3.1 数据', `章标题前的节算起始章，之后的章接着编 —— ${mixed}`);
  const eqDoc = [P('h1', '方法'), P('equation', '', { runs: [{ k: 'math', mathml: '<math/>', display: 1 }] })];
  const eq3 = [...equationLabels(eqDoc, (b) => b.auto, 'chapterDot', 3).values()][0];
  check(eq3 === '(3.1)', `起始章号 3：按章编号的公式编成 (3.1)（实际 ${eq3}）`);
  const numbered = [P('h1', '绪论', { label: '第1章' }), P('h1', '方法')];
  check(labels(numbered, 'auto', 'decimal') === '', '有 Word 自动编号的：自动模式不动');
  check(labels([P('h1', '1 绪论'), P('h1', '方法')], 'auto', 'decimal') === '', '有手打编号的：自动模式不动');
}

// ── 英文期刊模板（仿 MDPI：spike/layout/make_template_fixture_en.py）。这些规则只在英文文档上生效
{
  console.log('\n── 英文期刊模板 journal-template-en.docx');
  const data = new Uint8Array(readFileSync(`${root}fixtures/journal-template-en.docx`));
  const r = await analyze(data);
  const ps = paras(r.blocks);
  const expect: [string, BlockRole][] = [
    ['Article', 'keep'],
    ['Thermal Behaviour', 'title'],
    ['San Zhang', 'author'],
    ['1\tSchool of Energy', 'affiliation'],
    ['2\tDepartment of Physics', 'affiliation'],
    ['*\tCorrespondence', 'affiliation'],
    ['Abstract:', 'abstract'],
    ['Keywords:', 'keywords'],
    ['1. Introduction', 'h1'],
    ['2.1. Test Rig', 'h2'],
    ['Table 1.', 'tableCaption'],
    ['1 Values are averages', 'captionNote'],
    ['Figure 1.', 'figureCaption'],
    ['Scheme 1.', 'figureCaption'],
    ['Author Contributions:', 'body'],
    ['Funding:', 'body'],
    ['Conflicts of Interest:', 'body'],
    ['References', 'h1'],
    ['1.\tZhang', 'reference'],
    ['2.\tWang', 'reference'],
    ['Disclaimer', 'body'],
  ];
  for (const [prefix, role] of expect) {
    const hit = ps.find((p) => textOf(p).startsWith(prefix));
    check(!!hit && hit.auto === role, `「${prefix.replace('\t', '⇥')}」→ ${role}${hit && hit.auto !== role ? `（实际 ${hit.auto}：${hit.why}）` : hit ? '' : '（没找到）'}`);
  }

  const { profile } = await template(data, 'energies-template.docx');
  const S = profile.styles;
  check(S.title.sizePt === 18 && S.title.bold && S.title.leftIndentCm === 0, `题目：18pt 加粗、不缩进（${S.title.sizePt}pt 左 ${S.title.leftIndentCm}）`);
  check(S.author.sizePt === 10 && S.author.bold, `作者：10pt 加粗，不被单位行带成 8pt（${S.author.sizePt}pt）`);
  check(S.affiliation.sizePt === 8 && S.affiliation.leftIndentCm === 4.6 && S.affiliation.hangingChars > 0,
    `作者单位：8pt、左缩进 4.6 cm、悬挂（${S.affiliation.sizePt}pt 左 ${S.affiliation.leftIndentCm} 悬挂 ${S.affiliation.hangingChars}）`);
  check(S.body.leftIndentCm === 4.6 && S.h1.leftIndentCm === 4.6 && S.figureCaption.leftIndentCm === 4.6,
    `正文、一级标题、图题都左缩进 4.6 cm（${S.body.leftIndentCm} / ${S.h1.leftIndentCm} / ${S.figureCaption.leftIndentCm}）`);
  check(S.reference.leftIndentCm === 0 && S.tableText.leftIndentCm === 0, '参考文献、表格文字不跟正文左缩进');
  check(S.body.enFont === 'Palatino Linotype' && S.h4.enFont === 'Palatino Linotype',
    `没有示范的四级标题字体跟正文（${S.h4.enFont}），不冒出通用模板的 Times New Roman`);
  check(S.body.lineMode === 'multiple' && S.body.lineHeight === 1, `最小值 14 磅按单倍，不按字号折成倍数（${S.body.lineHeight}）`);

  const out = await format(data, profile, {});
  const zip = await JSZip.loadAsync(out.docx);
  const doc = await zip.file('word/document.xml')!.async('string');
  const sty = await zip.file('word/styles.xml')!.async('string');
  const bad = wellFormed(doc) ?? wellFormed(sty);
  check(!bad, `按提取的方案导出：XML 良构${bad ? ` —— ${bad}` : ''}`);
  const styleXml = (id: string) => new RegExp(`w:styleId="${id}"[\\s\\S]*?<\\/w:style>`).exec(sty)?.[0] ?? '';
  check(/<w:ind w:left="2608" w:leftChars="0"[^>]*w:firstLine=/.test(styleXml('TWBody')), '正文样式：w:left = 4.6 cm（2608 twip），首行缩进照旧');
  const aff = styleXml('TWAffiliation');
  const hang = Number(/w:hanging="(\d+)"/.exec(aff)?.[1] ?? 0);
  check(hang > 0 && new RegExp(`w:left="${2608 + hang}"`).test(aff), '作者单位样式：悬挂缩进叠在 4.6 cm 上（left = 2608 + hanging）');
  check(/w:pStyle w:val="TWAffiliation"/.test(paraWith(doc, 'School of Energy')), '单位行套上了作者单位样式');
  writeFileSync(`${outDir}journal-template-en-extracted.docx`, out.docx);

  // 老方案（存在浏览器里、没有作者单位和左缩进）：作者单位照作者信息补，左缩进 0 —— 排出来和以前一样
  const old = JSON.parse(JSON.stringify(LAYOUT_PRESETS.find((x) => x.id === 'enJournal')!));
  old.id = 'my-old';
  old.styles.author.sizePt = 13;
  delete old.styles.affiliation;
  for (const k of Object.keys(old.styles)) delete old.styles[k].leftIndentCm;
  const n = normalizeLayoutProfile(old)!;
  check(n.styles.affiliation.sizePt === 13 && n.styles.body.leftIndentCm === 0, '老方案补全：作者单位 = 作者信息、左缩进 0');
}

// ── 从期刊模板提取方案（template.ts / specs.ts）
{
  console.log('\n── 期刊模板 journal-template-cn.docx');
  const data = new Uint8Array(readFileSync(`${root}fixtures/journal-template-cn.docx`));
  const r = await analyze(data);
  const ps = paras(r.blocks);
  const expect: [string, BlockRole][] = [
    ['文章编号', 'keep'],
    ['基于多源数据的矿区', 'title'],
    ['张  三', 'author'],
    ['（1. 某某大学', 'author'],
    ['摘  要：', 'abstract'],
    ['关键词：', 'keywords'],
    ['中图分类号', 'keep'],
    ['A subsidence monitoring', 'title'],
    ['ZHANG San', 'author'],
    ['(1. School of Resources', 'author'],
    ['Abstract:', 'abstract'],
    ['收稿日期', 'keep'],
    ['基金项目', 'keep'],
    ['0  引  言', 'h1'],
    ['1  研究区与数据', 'h1'],
    ['1.1  数据来源', 'h2'],
    ['（a）沉降速率', 'captionNote'],
    ['Fig. 1', 'figureCaption'],
    ['Table 1', 'tableCaption'],
    ['注：数据截至', 'captionNote'],
    ['参考文献（References）：', 'h1'],
    ['[1] 王五', 'reference'],
    ['[4] 周八', 'reference'],
  ];
  for (const [prefix, role] of expect) {
    const hit = ps.find((p) => textOf(p).startsWith(prefix));
    check(!!hit && hit.auto === role, `「${prefix}」→ ${role}${hit && hit.auto !== role ? `（实际 ${hit.auto}：${hit.why}）` : hit ? '' : '（没找到）'}`);
  }
  check(r.hints.specs >= 3, `批注里认出成串的格式要求：${r.hints.specs} / ${r.hints.comments} 条（上传时据此问「要不要提取方案」）`);

  const { profile, report } = await template(data, '仿期刊投稿模板.docx');
  const S = profile.styles;
  const eq = (a: unknown, b: unknown) => JSON.stringify(a) === JSON.stringify(b);
  check(profile.name === '仿期刊投稿模板', `方案名取自文件名（${profile.name}）`);
  check(S.title.sizePt === 12 && S.title.bold && S.title.align === 'center' && S.title.cnFont === '宋体',
    `题目：小四宋体加粗居中（${S.title.sizePt}pt ${S.title.cnFont} ${S.title.bold} ${S.title.align}）`);
  check(S.author.sizePt === 10.5 && S.author.align === 'center', `作者：每段一票、平票取靠前的姓名行 → 五号居中（${S.author.sizePt}pt）`);
  check(S.abstract.sizePt === 9 && !S.abstract.bold && S.abstract.lineMode === 'exact' && S.abstract.lineExactPt === 12,
    `摘要：小五、标签加粗正文不加粗、固定值 12 磅（${S.abstract.sizePt}pt bold=${S.abstract.bold} ${S.abstract.lineMode} ${S.abstract.lineExactPt}）`);
  check(S.body.sizePt === 10.5 && S.body.firstLineIndentChars === 2 && S.body.lineMode === 'multiple' && S.body.lineHeight === 1
    && S.body.enFont === 'Times New Roman', `正文：五号、首行缩进 2 字符、单倍（${S.body.sizePt}pt 首行 ${S.body.firstLineIndentChars}）`);
  check(S.h1.bold && S.h1.sizePt === 10.5 && S.h1.firstLineIndentChars === 0, `一级标题：五号加粗顶格（bold=${S.h1.bold} ${S.h1.sizePt}pt）`);
  check(!S.h2.bold, '二级标题：「1.1」编号加粗、文字不加粗 → 按多数字符不加粗');
  check(S.h3.sizePt === 10.5 && report.roles.find((x) => x.role === 'h3')?.from.sizePt === 'spec',
    '三级标题：模板里没有示范，「各级标题」的批注照样管到');
  for (const role of ['figureCaption', 'tableCaption'] as const) {
    const st = S[role];
    check(st.sizePt === 9 && st.bold && st.align === 'center' && st.lineMode === 'exact' && st.lineExactPt === 12,
      `${role}：小五加粗居中、固定值 12 磅（批注）`);
  }
  const note = report.roles.find((x) => x.role === 'captionNote')!;
  check(S.captionNote.sizePt === 7.5 && note.conflicts.some((c) => c.includes('批注要求')),
    `图表注：批注说六号、示范（a）是小五 → 按批注，并在报告里标出来（${note.conflicts.join('；')}）`);
  check(S.reference.sizePt === 7.5 && S.reference.lineMode === 'exact' && S.reference.lineExactPt === 12 && S.reference.align === 'justify',
    `参考文献：六号、两端对齐、固定值 12 磅（${S.reference.sizePt}pt ${S.reference.lineMode} ${S.reference.lineExactPt}）`);
  check(S.tableText.sizePt === 7.5, `表格文字：六号（${S.tableText.sizePt}pt）`);
  check(eq(profile.page, {
    apply: true, paper: 'A4', marginTopCm: 2.54, marginBottomCm: 2.54, marginLeftCm: 1.9, marginRightCm: 1.9,
    pageNumber: NO_PAGE_NUMBER, lineNumbers: NO_LINE_NUMBERS, toc: NO_TOC, header: NO_HEADER,
  }),
    `页面：A4，上下 2.54 左右 1.9 cm（${JSON.stringify(profile.page)}）`);
  check(profile.table.mode === 'threeLine' && profile.table.outerRulePt === 1 && profile.table.innerRulePt === 0.5 && profile.table.centerTable,
    `表格：边框写在单元格上的三线表，顶底 1 磅、栏目线 0.5 磅、居中（${JSON.stringify(profile.table)}）`);
  check(profile.references.numbering === 'bracket' && profile.references.citeSup === 'on',
    `参考文献序号 [1]、正文引用上标（${profile.references.numbering} / ${profile.references.citeSup}）`);
  check(profile.headings.mode === 'keep', '引言编号为 0：章节编号保持原稿');
  check(report.notes.some((n) => n.includes('「参考文献」标题的要求')), '挂在「参考文献」标题上的要求不套到一级标题上，写进提示');
  check(report.notes.some((n) => n.includes('图表注的对齐要求不一致')) === false && S.captionNote.align === 'center',
    '「图注居中……表注顶格」：顶格是不缩进、不是左对齐，不算矛盾');

  // 按提取出的方案把模板自己排一遍：XML 良构、样式真的写进去了
  const out = await format(data, profile, {});
  const zip = await JSZip.loadAsync(out.docx);
  const doc = await zip.file('word/document.xml')!.async('string');
  const sty = await zip.file('word/styles.xml')!.async('string');
  const bad = wellFormed(doc) ?? wellFormed(sty);
  check(!bad, `按提取的方案导出：XML 良构${bad ? ` —— ${bad}` : ''}（排了 ${out.stats.styled} 段）`);
  const refStyle = /w:styleId="TWReference"[\s\S]*?<\/w:style>/.exec(sty)?.[0] ?? '';
  check(/w:line="240" w:lineRule="exact"/.test(refStyle) && /<w:sz w:val="15"\/>/.test(refStyle), '参考文献样式：固定值 12 磅、六号');
  check(paraWith(doc, '文章编号').includes('<w:b/>'), '文章信息行原样保留（加粗还在）');
  writeFileSync(`${outDir}journal-template-cn-extracted.docx`, out.docx);

  // 批注解析的几个坑
  const one = (text: string, anchor: Parameters<typeof parseSpecText>[1] = null) => parseSpecText(text, anchor);
  const tg = one('文中层次标题顶格；序号为五号字', 'h1');
  check(tg.rules.every((x) => x.set.align === undefined) && tg.rules.some((x) => x.set.firstLineIndentChars === 0),
    '「顶格」= 不缩进，不是左对齐');
  check(!one('中文摘要不少于500字，第五部分为结论', 'abstract').rules.length, '「500字」「第五部分」不是字号');
  const q = one('写为“参考文献（References）：”左对齐、五号字', null);
  check(!q.rules.length && q.orphans.length === 1, '引号里的示例文字不当主语；没主语、没挂靠的要求不乱套');
  const two = one('图注在图下居中位置；表注在表下左对齐', null);
  check(two.rules.length === 2, '分号切开的两句各管各的（同一角色的矛盾在合并时处理）');
  const explicit = one('一级标题黑体三号居中，段前24磅段后18磅；二级标题黑体四号，行距固定值20磅', null);
  check(explicit.rules[0]?.roles.join() === 'h1' && explicit.rules[0].set.sizePt === 16 && explicit.rules[0].set.spaceBeforePt === 24
    && explicit.rules[1]?.roles.join() === 'h2' && explicit.rules[1].set.lineExactPt === 20, '说明条文：一级、二级标题各自的字号、段前段后、固定行距');
}

// ── 文字写的公式 → Word 公式（shared/textmath.ts + layout/latex.ts）
{
  console.log('\n── 文字公式');
  // 2026-10 用户那篇采空区论文里的 8 个公式（全是文字敲的）+ 几种常见写法
  const cases: [string, string][] = [
    ['dₘ = 2fm / [4 + π(kₚ − 1)]', 'd_{m}=\\frac{2fm}{4+\\pi \\left(k_{p}-1\\right)}'],
    ['b = B + 2dₘ', 'b=B+2d_{m}'],
    ['Y = 0.0049mH', 'Y=0.0049mH'],
    ['Hₗᵢ = 100ΣM / (1.6ΣM + 3.6) ± 5.6', 'H_{li}=\\frac{100\\Sigma M}{1.6\\Sigma M+3.6}\\pm 5.6'],
    ['β = π/4 − φ₀/2 + ½arctan(3L/h)', '\\beta=\\frac{\\pi }{4}-\\frac{{\\varphi }_{0}}{2}+\\frac{1}{2}\\arctan \\left(\\frac{3L}{h}\\right)'],
    ['β上帮 = π/4 − (φ+α)/2 + ½arctan(3h/L)', '{\\beta }_{\\text{上帮}}=\\frac{\\pi }{4}-\\frac{\\varphi+\\alpha }{2}+\\frac{1}{2}\\arctan \\left(\\frac{3h}{L}\\right)'],
    ['x = (-b ± √(b² - 4ac)) / 2a', 'x=\\frac{-b\\pm \\sqrt{b^{2}-4ac}}{2a}'],
    ['y = 1/sin(x)', 'y=\\frac{1}{\\sin \\left(x\\right)}'],
    ['σ_max = M_(x,max) y / I_z', '{\\sigma }_{\\max}=\\frac{M_{x,\\max }y}{I_{z}}'],
    // 2026-10 用户那篇算力—绿电失配论文（格式转换的 Markdown）：Σ_j 是求和号、_i,2024 是面板下标
    ['sC_it = C_it / Σ_j C_jt', 'sC_{it}=\\frac{C_{it}}{\\sum_{j}C_{jt}}'],
    ['b ln(GCSM_i,2019) + e_i', 'b\\ln \\left(GCSM_{i,2019}\\right)+e_{i}'],
  ];
  for (const [src, want] of cases) {
    const got = linearToLatex(src);
    check(got === want && latexToOmml(got) !== null, `「${src}」→ ${got}${got === want ? '' : `（应为 ${want}）`}`);
  }
  const run = (s: string, extra: object = {}) => ({ k: 't' as const, s, ...extra });
  const wordSub = textFormulaOf({ runs: [run('H'), run('li', { sub: 1 }), run(' = 100ΣM / (1.6ΣM + 3.6)，'), { k: 'tab' as const }, run('(5)')] });
  check(wordSub?.linear === 'Hₗᵢ = 100ΣM / (1.6ΣM + 3.6)' && wordSub.number === '(5)' && wordSub.tail === '，',
    `Word「下标」格式 → Unicode 下标字母，编号和句末标点拆出来（${JSON.stringify(wordSub)}）`);
  const notFormula = ['如图 1 所示，结果见表 2 (3)', '式中：f = 1/tan φᵣ；b 为宽度 (1)', '岩石强度 = 1 (2)', 'Y = 0.0049mH'];
  check(notFormula.every((t) => !looksLikeTextFormula({ runs: [run(t)] })), '正文句子、「式中：」说明、汉字开头的、没编号的都不当文字公式');
  check(latexToOmml('\\href{http://x}{a}') === null && latexToOmml('\\frac{1}{') === null, 'LaTeX 排不出来（或 \\href 这类）→ null，导出时保持原文');
  check(/&lt;/.test(latexToOmml('\\Delta<0') ?? ''), 'OMML 里的 < 转义了');

  const data = new Uint8Array(readFileSync(`${root}fixtures/journal-template-cn.docx`));
  const r = await analyze(data);
  const ps = paras(r.blocks);
  const eq1 = ps.find((p) => textOf(p).startsWith('dₘ = 2fm'))!;
  const eq2 = ps.find((p) => textOf(p).startsWith('σmax') || textOf(p).startsWith('σ'))!;
  check(eq1?.auto === 'equation' && eq2?.auto === 'equation', `两个文字公式认成「公式」（${eq1?.auto} / ${eq2?.auto}：${eq1?.why}）`);
  const latex = (p: LayoutPara) => linearToLatex(textFormulaOf(p)!.linear);
  const formulas = { [eq1.id]: latex(eq1), [eq2.id]: latex(eq2) };
  check(formulas[eq2.id] === '{\\sigma }_{\\max}=\\frac{M}{W}', `Word 下标格式的那个：${formulas[eq2.id]}`);

  const exportDoc = async (profile: LayoutProfile, f: Record<number, string>) => {
    const out = await format(data, profile, {}, {}, f);
    const doc = await docXml(out.docx);
    return { doc, bad: wellFormed(doc) };
  };
  const base = LAYOUT_PRESETS[0];
  const a = await exportDoc(base, formulas);
  const p1 = paraWith(a.doc, '>(1)<');
  const p2 = paraWith(a.doc, '>(2)<');
  check(!a.bad && p1.includes('<m:oMath') && p1.includes('<m:f>') && p1.includes('<m:sSub>') && !p1.includes('2fm /'),
    `公式 (1) 换成了 Word 公式：分式、下标都在，原来的文字没了${a.bad ? ` —— ${a.bad}` : ''}`);
  check(p1.includes('w:val="center"') && p1.includes('w:val="right"') && /<w:tab\/>[\s\S]*<m:oMath[\s\S]*<w:tab\/>/.test(p1),
    '没开编号：沿用原来的 (1)，居中制表位放公式、右对齐制表位放编号');
  check(p2.includes('<m:oMath') && visible(p2).trim() === '(2)', 'Word 下标格式的公式 (2) 也换了');

  const b = await exportDoc({ ...base, equation: { ...base.equation, numbering: 'chapterDot' } }, formulas);
  check(/>\(\d+\.1\)</.test(b.doc) && /<m:oMath[\s\S]*?>\(\d+\.\d\)</.test(b.doc), '开了按章编号：文字公式也参与重编 (x.1)、(x.2)');

  const c = await exportDoc(base, { [eq1.id]: formulas[eq1.id] });
  check(paraWith(c.doc, '>(1)<').includes('<m:oMath') && !paraWith(c.doc, 'M / W').includes('<m:oMath'),
    '前端没送的（用户选了保持原文）原样保留文字');
  const d = await exportDoc(base, { [eq1.id]: '\\frac{1}{' });
  check(!d.bad && !paraWith(d.doc, '2fm /').includes('<m:oMath'), '送来的 LaTeX 排不出来：保持原文，导出不失败');
  const e = await exportDoc({ ...base, equation: { ...base.equation, convertText: false } }, formulas);
  check(!e.doc.includes('<m:oMath'), '方案里关了「文字公式转 Word 公式」：一个都不转');
  const body = ps.find((p) => textOf(p).startsWith('沉降盆地'))!;
  const f = await exportDoc(base, { [body.id]: 'x=1' });
  check(!paraWith(f.doc, '沉降盆地').includes('<m:oMath'), '不是「公式」段的不认（不给前端往正文里塞公式的口子）');
}

// ── 目录（toc.ts）：认出原有目录、原处换成 TOC 域 / 删掉；没有就插在第一章前面
{
  console.log('\n── 目录');
  const thesis = legacyThesis();
  const withToc = (mode: 'keep' | 'add' | 'remove', title = '目录'): LayoutProfile =>
    // 章前分页保持原稿：这里看的是目录自己补的分页（每章另起一页另有一节测）
    ({ ...thesis, chapterBreak: 'keep', page: { ...thesis.page, toc: { mode, levels: 3, title } } });
  const run = async (data: Uint8Array, profile: LayoutProfile, tocPages: Record<string, number> = {}) => {
    const out = await format(data, profile, {}, {}, {}, {}, tocPages);
    const zip = await JSZip.loadAsync(out.docx);
    const doc = await zip.file('word/document.xml')!.async('string');
    const styles = await zip.file('word/styles.xml')!.async('string');
    const settings = await zip.file('word/settings.xml')?.async('string') ?? '';
    return { out, doc, styles, settings, bad: wellFormed(doc) ?? wellFormed(styles) };
  };
  const count = (s: string, re: RegExp) => s.match(re)?.length ?? 0;
  const TOC_FIELD = /<w:instrText[^>]*> TOC \\o/g;

  // Word 插的目录：内容控件 + TOC 域，单独一节
  const word = new Uint8Array(readFileSync(`${root}fixtures/toc-word.docx`));
  const wa = await analyze(word);
  const wp = paras(wa.blocks);
  const flagged = wp.filter((p) => p.toc === 'title' || p.toc === 'entry');
  check(flagged[0]?.toc === 'title' && textOf(flagged[0]) === '目录' && flagged.length === 6,
    `Word 目录：标题 + 4 条 + 域结尾段都认出来了（${flagged.map((p) => `${p.toc}:${textOf(p).slice(0, 6)}`).join(' ')}）`);
  check(flagged.filter((p) => !p.empty).every((p) => p.auto === 'keep'), '原有目录的段落识别成「保持原样」');
  const heads = wp.filter((p) => /^h[1-4]$/.test(p.auto)).map(textOf);
  check(heads[0] === '第1章 绪论' && heads.includes('2.1.1 样本选择'), `正文标题照常认（${heads.join(' / ')}）`);

  const keep = await run(word, withToc('keep'));
  check(count(keep.doc, TOC_FIELD) === 1 && keep.doc.includes('_Toc1000') && !keep.doc.includes('_TocTW'),
    '目录「不改」：原目录原样留着，不加书签');

  const sects = count(keep.doc, /<w:sectPr\b/g);
  const pages = Object.fromEntries(heads.map((_, i) => [String(wp.filter((p) => /^h[1-4]$/.test(p.auto))[i].id), i + 1]));
  const add = await run(word, withToc('add'), pages);
  const entries = heads.filter((h) => !h.startsWith('2.1.1')); // 列到三级：2.1.1 是三级，也在
  check(!add.bad, `生成目录：XML 良构${add.bad ? ` —— ${add.bad}` : ''}`);
  check(count(add.doc, TOC_FIELD) === 1 && !add.doc.includes('_Toc1000'), '原处换成新的 TOC 域，旧目录项（指向旧书签的）没了');
  check(count(add.doc, /PAGEREF _TocTW\d+/g) === heads.length && count(add.doc, /<w:bookmarkStart[^>]*_TocTW/g) === heads.length,
    `每个标题一条目录项、一个书签（${heads.length} 条，含三级标题；参考文献也在）`);
  check(add.doc.indexOf('<w:sdtContent>') < add.doc.indexOf(' TOC \\o') && add.doc.indexOf(' TOC \\o') < add.doc.indexOf('</w:sdtContent>'),
    '新目录还在原来的内容控件里');
  check(count(add.doc, /<w:sectPr\b/g) === sects && /lowerRoman/.test(add.doc), '目录那一节的分节符（罗马数字页码）留着');
  const tocPara = paraWith(add.doc, 'PAGEREF _TocTW');
  check(visible(tocPara).includes('第1章 绪论\t1'), `预填了标题文字与预览估的页码（${visible(tocPara).slice(0, 20)}）`);
  check(visible(paraWith(add.doc, 'w:val="TOCHeading"')) === '目录', '目录标题换成方案里的文字、套「TOC 标题」样式');
  check(/w:styleId="TOC1"[\s\S]*?<w:rFonts[^>]*w:eastAsia="黑体"/.test(add.styles)
    && /w:styleId="TOC2"[\s\S]*?w:leftChars="200"/.test(add.styles)
    && /w:styleId="TOCHeading"[\s\S]*?<w:outlineLvl w:val="9"\/>/.test(add.styles),
  '目录 1 跟一级标题字体（黑体），目录 2 缩进 2 字符，TOC 标题不进目录（大纲级别 9）');
  check(count(add.styles, /w:styleId="TOC1"/g) === 1 && count(add.styles, /w:styleId="TOCHeading"/g) === 1, '已有的目录样式就地重写，不重复建');
  // 自定义目录字体字号：标题 18pt 楷体不加粗、目录项 10.5pt 仿宋、一级目录宋体加粗
  const custom = withToc('add');
  custom.page.toc = {
    ...NO_TOC, mode: 'add', levels: 3, title: '目录',
    font: {
      custom: true,
      title: { sizePt: 18, cnFont: '楷体', enFont: 'Arial', bold: false },
      entry: { sizePt: 10.5, cnFont: '仿宋', enFont: 'Arial' },
      level1: { cnFont: '宋体', enFont: 'Arial', bold: true },
    },
  };
  const cf = await run(word, custom);
  const styleOf = (id: string) => [...cf.styles.matchAll(/<w:style\b[\s\S]*?<\/w:style>/g)].map((m) => m[0])
    .find((x) => x.includes(`w:styleId="${id}"`)) ?? '';
  const head = styleOf('TOCHeading');
  const t1 = styleOf('TOC1');
  const t2 = styleOf('TOC2');
  check(/w:eastAsia="楷体"/.test(head) && /<w:sz w:val="36"\/>/.test(head) && /<w:b w:val="0"\/>/.test(head),
    '自定义：目录标题 18pt 楷体、不加粗');
  check(/w:eastAsia="宋体"/.test(t1) && /<w:b\/>/.test(t1) && /<w:sz w:val="21"\/>/.test(t1), '自定义：一级目录宋体加粗、10.5pt');
  check(/w:eastAsia="仿宋"/.test(t2) && /<w:sz w:val="21"\/>/.test(t2) && /<w:b w:val="0"\/>/.test(t2), '自定义：二级目录仿宋 10.5pt、不加粗');
  check(add.settings.includes('<w:updateFields w:val="true"/>'), 'Word 打开时刷新域（页码以 Word 为准）');
  writeFileSync(`${outDir}toc-word-add.docx`, add.out.docx);

  // 同一篇排第二遍：认回上次生成的目录，书签不越攒越多
  const again = await run(add.out.docx, withToc('add'));
  check(!again.bad && count(again.doc, TOC_FIELD) === 1 && count(again.doc, /<w:bookmarkStart[^>]*_TocTW/g) === heads.length,
    `排第二遍：还是一个目录、${heads.length} 个书签`);

  const rm = await run(word, withToc('remove'));
  check(!rm.bad && count(rm.doc, /> TOC /g) === 0 && !rm.doc.includes('<w:sdt>') && !visible(rm.doc).includes('目录'),
    '删除目录：TOC 域、标题、内容控件都没了');
  check(count(rm.doc, /<w:sectPr\b/g) === sects, '删除目录：分节符留着（正文照样从第 1 页编）');

  // 手打的目录
  const manual = new Uint8Array(readFileSync(`${root}fixtures/toc-manual.docx`));
  const ma = await analyze(manual);
  const mp = paras(ma.blocks);
  const mf = mp.filter((p) => p.toc === 'title' || p.toc === 'entry');
  check(mf.length === 8 && mf[0].toc === 'title' && mf.every((p) => p.auto === 'keep'),
    `手打目录：「目 录」+ 7 行都认成目录、保持原样（${mf.length} 段）`);
  const mh = mp.filter((p) => p.auto === 'h1').map(textOf);
  check(mh[0] === '第1章 绪论' && !mh.some((t) => /……|\t/.test(t)), `手打目录的行不再被当成一级标题（${mh.join(' / ')}）`);
  const madd = await run(manual, withToc('add'));
  check(!madd.bad && count(madd.doc, TOC_FIELD) === 1 && !visible(madd.doc).includes('……'), '手打目录换成了自动目录');

  check(paraWith(madd.doc, ' TOC \\o').length > 0 && /pageBreakBefore/.test(paraWith(madd.doc, '>目录<')),
    '原目录前后没分页：换上的新目录也单独占一页');

  // pandoc 转的书：开头空的目录域 + 摘要后面列表写的目录（没页码、列了正文没有的「前言」）
  const pandoc = new Uint8Array(readFileSync(`${root}fixtures/toc-pandoc.docx`));
  const pa0 = await analyze(pandoc);
  const pp = paras(pa0.blocks);
  const titles = pp.filter((p) => p.toc === 'title').map(textOf);
  check(titles.join('|') === 'Table of Contents|目录' && pp.filter((p) => p.toc === 'entry' && !p.empty).length === 11,
    `两个目录都认出来：空目录域、列表写的目录（含正文里没有的「前言」）—— ${titles.join(' / ')}`);
  check(pp.find((p) => textOf(p).startsWith('基于某某方法'))?.auto === 'title', '套了标题 1、紧跟着摘要的书名认成论文标题（不进目录）');
  check(tocMainAt(pa0.blocks) === pp.find((p) => p.toc === 'title' && textOf(p) === '目录')!.id, '新目录放在作者自己写的目录那里（条目多的那个）');
  const padd = await run(pandoc, withToc('add'));
  const pdocVis = visible(padd.doc);
  check(!padd.bad && count(padd.doc, TOC_FIELD) === 1 && !padd.doc.includes('<w:sdt>') && !pdocVis.includes('Table of Contents'),
    '只剩一个新目录：开头的空目录域连内容控件一起删掉');
  check(pdocVis.indexOf('关键词') < pdocVis.indexOf('目录') && !/<w:t>前言<\/w:t>/.test(padd.doc)
    && !paraWith(padd.doc, 'PAGEREF').includes('基于某某'), '新目录在关键词后面；列表里的「前言」和书名都不在新目录里');
  check(/<w:bookmarkStart[^>]*w:id="90"/.test(padd.doc) && /<w:bookmarkEnd w:id="90"\/>/.test(padd.doc), '「目录」上的书签搬过来了，没有落单的书签结尾');

  // ── 重复的图表题（shared 的 duplicateCaptions）
  {
    let id = 1000;
    const P = (role: BlockRole, t: string, extra: Partial<LayoutPara> = {}): LayoutPara =>
      ({ k: 'p', id: id++, auto: role, why: '', runs: [{ k: 't', s: t }], ...extra });
    const dupOf = (list: LayoutPara[]) => [...duplicateCaptions(list, (b) => b.auto)].map((x) => x - list[0].id);
    check(dupOf([P('figure', ''), P('figureCaption', '图1 框架'), P('figureCaption', '图1  框架')]).join() === '2',
      '紧挨着、文字一样（空白不算）的两段图题：后一段算重复');
    check(dupOf([P('figureCaption', '图1 框架'), P('body', '', { empty: 1 }), P('figureCaption', '图1 框架'),
      P('figureCaption', '图1 框架')]).join() === '2,3', '隔着空段也算；三连的只留第一段');
    check(dupOf([P('figureCaption', '图1 框架'), P('body', '正文'), P('figureCaption', '图1 框架')]).join() === ''
      && dupOf([P('figureCaption', '图1 框架'), P('figureCaption', '图1 结构')]).join() === ''
      && dupOf([P('figureCaption', '表1 变量'), P('tableCaption', '表1 变量')]).join() === '',
    '隔着正文的、文字不同的、一个图题一个表题的：都不算');
  }
  const pdup = await run(pandoc, withToc('keep'));
  check(count(visible(pdup.doc), /图1-1 研究框架/g) === 1 && /w:name="fig11"/.test(pdup.doc) && /<w:bookmarkEnd w:id="91"\/>/.test(pdup.doc)
    && pdup.out.stats.dupCaptions === 1, '重复的图题删掉后一段，段上的书签留着');
  const pkeep = await run(pandoc, { ...withToc('keep'), cleanup: { ...thesis.cleanup, dedupeCaptions: false } });
  check(count(visible(pkeep.doc), /图1-1 研究框架/g) === 2, '关掉「删除重复的图题、表题」：两段都留着');
  const pfi = await run(pandoc, { ...thesis, page: { ...thesis.page, toc: { ...NO_TOC, figures: 'separate' } } });
  check(count(pfi.doc, /PAGEREF _TocTW/g) === 2, '插图目录里重复的图题只列一次（1 图 + 1 表）');

  // ── 图表索引
  const withFig = (figures: LayoutProfile['page']['toc']['figures'], mode: 'keep' | 'add' | 'remove' = 'keep'): LayoutProfile =>
    ({ ...thesis, page: { ...thesis.page, toc: { ...NO_TOC, mode, figures } } });
  const FIG_FIELD = /> TOC \\h \\z \\t "TW (图题|表题),9" </g;
  const wf = wp.filter((p) => p.toc === 'figTitle' || p.toc === 'figEntry');
  check(wf.map(textOf).join('|') === '表格目录|表2-1 变量定义\t3' && wf.every((p) => p.auto === 'keep'),
    `Word 题注目录（TOC \\c "表"）认成图表索引、保持原样（${wf.map(textOf).join(' / ')}）`);
  check(wp.find((p) => textOf(p) === '表2-1 变量定义')?.auto === 'tableCaption', '正文里的表题照常认');
  const fsep = await run(word, withFig('separate'));
  const fv = visible(fsep.doc);
  check(!fsep.bad && count(fsep.doc, FIG_FIELD) === 2 && !fsep.doc.includes('\\c "表"') && count(fsep.doc, TOC_FIELD) === 1,
    '图表索引「分开」：原题注目录换成插图目录、表格目录两个域（按图题、表题样式收集），原目录不动');
  check(fv.indexOf('插图目录') < fv.indexOf('图1-1 研究框架') && fv.indexOf('表格目录') < fv.indexOf('表2-1 变量定义')
    && fv.indexOf('表格目录') < fv.indexOf('第1章 绪论', fv.indexOf('表格目录')), '插图目录、表格目录都在原来的位置（第一章之前）');
  check(/w:styleId="TOC9"/.test(fsep.styles) && paraWith(fsep.doc, 'PAGEREF _TocTW').includes('w:val="TOC9"'),
    '图表索引条目套「目录 9」样式（Word 刷新后也是它）');
  check(count(fsep.doc, /<w:bookmarkStart[^>]*_TocTW/g) === 2, '图题、表题各一个书签（目录不改，标题不加书签）');
  check(count(fsep.doc, /<w:sectPr\b/g) === sects, '图表索引：分节符留着');
  const again2 = await run(fsep.out.docx, withFig('separate'));
  check(!again2.bad && count(again2.doc, FIG_FIELD) === 2 && count(again2.doc, /<w:bookmarkStart[^>]*_TocTW/g) === 2,
    '排第二遍：认回上次生成的图表索引，还是两个域、两个书签');
  const fcomb = await run(word, withFig('combined', 'add'));
  const cv = visible(fcomb.doc);
  check(!fcomb.bad && count(fcomb.doc, FIG_FIELD) === 2 && count(cv.match(/图表索引/g)?.join() ?? '', /图表索引/g) === 1
    && cv.indexOf('图表索引') < cv.indexOf('图1-1') && cv.indexOf('图1-1') < cv.indexOf('表2-1'),
  '合成一个图表索引：一个标题、先图后表两个域；目录同时生成');
  const frm = await run(word, withFig('remove'));
  check(!frm.bad && !frm.doc.includes('\\c "表"') && !visible(frm.doc).includes('表格目录') && count(frm.doc, TOC_FIELD) === 1,
    '删除图表索引：题注目录没了，目录还在');

  const mfig = mp.filter((p) => p.toc === 'figTitle' || p.toc === 'figEntry');
  check(mfig.length === 3 && mp.find((p) => textOf(p) === '第1章 绪论')?.auto === 'h1',
    `手打的「图表索引」紧跟在目录后面：单独认出来（${mfig.length} 段），不吞后面的第一章标题`);
  const mcomb = await run(manual, withFig('combined', 'add'));
  check(!mcomb.bad && !visible(mcomb.doc).includes('……') && count(visible(mcomb.doc).match(/图表索引/g)?.join() ?? '', /图表索引/g) === 1,
    '手打的目录、图表索引都换成了自动的');

  // 没有图表索引：跟在新目录后面；也不生成目录时，插在第一章前面
  const messy = new Uint8Array(readFileSync(`${root}fixtures/messy-cn.docx`));
  const pf = await run(messy, withFig('separate', 'add'));
  const pv = visible(pf.doc);
  const order = ['目录', '插图目录', '表格目录'].map((t) => pv.indexOf(t));
  check(!pf.bad && order.every((x, i) => x >= 0 && (i === 0 || x > order[i - 1])) && order[2] < pv.indexOf('1 引言', order[2]),
    '没有原图表索引：目录 → 插图目录 → 表格目录，都在第一章前面');
  check(['w:val="TOCHeading"/><w:pageBreakBefore/>'].every((x) => count(pf.doc, new RegExp(x.replace(/[/]/g, '\\/'), 'g')) === 3),
    '目录、插图目录、表格目录各自另起一页');
  const pk = await run(messy, withFig('combined'));
  const kv = visible(pk.doc);
  check(!pk.bad && count(pk.doc, FIG_FIELD) === 2 && kv.indexOf('关键词') < kv.indexOf('图表索引')
    && paraWith(pk.doc, '_TocTW8"/>') === '' && paraWith(pk.doc, 'w:val="TOCHeading"').includes('<w:pageBreakBefore/>'),
  '只生成图表索引（目录不改、文中没目录）：插在第一章前面，单独占一页');

  // 没有目录：插在第一章前面，单独占一页
  const plain = new Uint8Array(readFileSync(`${root}fixtures/messy-cn.docx`));
  const pa = await analyze(plain);
  check(!paras(pa.blocks).some((p) => p.toc), '没有目录的文档：不标目录');
  const pin = await run(plain, withToc('add'));
  const at = pin.doc.indexOf('w:val="TOCHeading"');
  const introPara = paraWith(pin.doc, '_TocTW8"/>'); // 「1 引言」标题段：书签在它段首
  const intro = pin.doc.indexOf(introPara);
  const abs = pin.doc.indexOf('关键词');
  check(!pin.bad && count(pin.doc, TOC_FIELD) === 1 && abs < at && at < intro && visible(introPara).includes('引言'),
    '插在摘要之后、第一章（1 引言）之前');
  check(paraWith(pin.doc, 'w:val="TOCHeading"').includes('<w:pageBreakBefore/>')
    && introPara.includes('<w:pageBreakBefore/>'), '目录前后都分页：目录单独占一页');
  writeFileSync(`${outDir}messy-cn-toc.docx`, pin.out.docx);
  const none = await run(plain, withToc('add', ''));
  check(!none.doc.includes('TOCHeading"/>') && paraWith(none.doc, ' TOC \\o').includes('<w:pageBreakBefore/>'),
    '目录标题留空：不要标题，分页加在第一条上');
  const rmNone = await run(plain, withToc('remove'));
  const keepNone = await run(plain, withToc('keep'));
  check(rmNone.doc === keepNone.doc, '没有目录时「删除目录」什么也不做');
}

// ── 页码从第一章 / 指定标题开始：前面那部分单独一节（罗马数字或不显示），正文从 1 编
{
  console.log('\n── 页码从中间开始');
  const thesis = legacyThesis();
  const withPN = (from: 'first' | 'chapter' | 'heading', front: 'upperRoman' | 'lowerRoman' | 'none' = 'upperRoman',
    tocMode: 'keep' | 'add' = 'keep'): LayoutProfile => ({
    ...thesis,
    chapterBreak: 'keep', // 看的是补的分节符怎么换页（每章另起一页另有一节测）
    page: {
      ...thesis.page,
      pageNumber: { ...NO_PAGE_NUMBER, mode: 'add', from, front },
      toc: { ...NO_TOC, mode: tocMode },
    },
  });
  const run = async (data: Uint8Array, profile: LayoutProfile, pageFrom: number | null = null) => {
    const out = await format(data, profile, {}, {}, {}, {}, {}, pageFrom);
    const zip = await JSZip.loadAsync(out.docx);
    const doc = await zip.file('word/document.xml')!.async('string');
    const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
    const ridOf = (target: string) => new RegExp(`Id="([^"]+)"[^>]*Target="${target}"|Target="${target}"[^>]*Id="([^"]+)"`).exec(rels);
    const rid = (target: string) => { const m = ridOf(target); return m ? m[1] ?? m[2] : null; };
    const sects = [...doc.matchAll(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g)].map((m) => ({ xml: m[0], at: m.index! }));
    return { out, zip, doc, rid, sects, bad: wellFormed(doc) };
  };
  const at = (doc: string, needle: string) => doc.indexOf(needle);

  // 单节文档：第一章前面补一个「下一页」分节符
  const messy = new Uint8Array(readFileSync(`${root}fixtures/messy-cn.docx`));
  const a = await run(messy, withPN('chapter'));
  const intro = at(a.doc, '>1 引言<') >= 0 ? at(a.doc, '>1 引言<') : at(a.doc, '引言');
  check(!a.bad && a.sects.length === 2, `补了一个分节符：两节（${a.sects.length}）${a.bad ? ` —— ${a.bad}` : ''}`);
  const [front, body] = a.sects;
  check(front.at < intro && at(a.doc, '关键词') < front.at, '分节符在关键词之后、第一章（1 引言）之前');
  const frontRid = a.rid('footerTWfront.xml');
  const mainRid = a.rid('footerTW.xml');
  check(!!frontRid && front.xml.includes(`r:id="${frontRid}"`) && /w:fmt="upperRoman"/.test(front.xml) && /w:start="1"/.test(front.xml),
    '前面那部分：罗马数字页脚、从 Ⅰ 编', front.xml.slice(0, 200));
  check(!!mainRid && body.xml.includes(`r:id="${mainRid}"`) && /w:fmt="decimal"/.test(body.xml) && /w:start="1"/.test(body.xml)
    && body.xml.includes('<w:type w:val="nextPage"/>'), '正文那一节：阿拉伯数字从 1 编、下一页开始');
  const frontFoot = await a.zip.file('word/footerTWfront.xml')!.async('string');
  check(/ PAGE /.test(frontFoot) && !/NUMPAGES|第 /.test(frontFoot), '前面那部分的页脚只有页码数字');
  // 排第二遍：认回已有的分节符，不再补
  const again = await run(a.out.docx, withPN('chapter'));
  check(!again.bad && again.sects.length === 2, `排第二遍：还是两节（${again.sects.length}）`);

  // 不显示页码
  const none = await run(messy, withPN('chapter', 'none'));
  const blankRid = none.rid('footerTWblank.xml');
  check(!!blankRid && none.sects[0].xml.includes(`r:id="${blankRid}"`) && !/w:fmt="upperRoman"/.test(none.sects[0].xml),
    '前面那部分选「不显示页码」：空页脚');

  // 指定的标题：从「2 研究方法」开始
  const pa = paras((await analyze(messy)).blocks);
  const h = pa.find((p) => textOf(p).startsWith('2 研究方法'))!;
  const c = await run(messy, withPN('heading'), h.id);
  check(!c.bad && c.sects.length === 2 && c.sects[0].at > at(c.doc, '1.2 研究现状') && c.sects[0].at < at(c.doc, '2 研究方法'),
    '指定从「2 研究方法」开始：分节符在它前面');
  const d = await run(messy, withPN('heading'), 999999);
  check(d.sects.length === 2 && d.sects[0].at < at(d.doc, '引言'), '指定的不是一级标题：按第一章算');

  // 同时生成目录：目录 → 分节符 → 第一章，目录归前面那部分；第一章另起一页，分节符用「连续」不多出白纸
  const t = await run(messy, withPN('chapter', 'upperRoman', 'add'));
  const tocAt = at(t.doc, ' TOC \\o');
  const firstBody = t.sects[0];
  const chap = t.doc.indexOf('_TocTW8"/>');
  check(!t.bad && tocAt < firstBody.at && firstBody.at < chap, '目录在分节符前面（用罗马数字页码），第一章在后面');
  check(t.sects[1].xml.includes('<w:type w:val="continuous"/>') && paraWith(t.doc, '_TocTW8"/>').includes('<w:pageBreakBefore/>'),
    '第一章段前分页 + 连续分节符：不多出白纸');

  // 本来就分了节（目录单独一节、罗马数字）：用原来的分节符，不再补
  const word = new Uint8Array(readFileSync(`${root}fixtures/toc-word.docx`));
  const w0 = (await JSZip.loadAsync(word)).file('word/document.xml')!;
  const before = ((await w0.async('string')).match(/<w:sectPr\b/g) ?? []).length;
  const w = await run(word, withPN('chapter'));
  check(!w.bad && w.sects.length === before, `原来就分了节：不再补分节符（${w.sects.length}）`);
  check(/w:fmt="upperRoman"/.test(w.sects[0].xml) && /w:fmt="decimal"/.test(w.sects[1].xml) && /w:start="1"/.test(w.sects[1].xml),
    '原来的罗马数字（小写）按设置改成大写，正文从 1 编');

  // 从第一页编：和原来一样，只有一节、不补分节符
  const f = await run(messy, withPN('first'));
  check(f.sects.length === 1 && !f.zip.file('word/footerTWfront.xml'), '从第一页编：不分节、不加前面那部分的页脚');
}

// ── 「摘要」单独一行（cleanup.abstractHeadLine）：「摘要：……」拆成两段；摘要正文前没写「摘要」的补一行
{
  console.log('\n── 「摘要」单独一行');
  const thesis = LAYOUT_PRESETS.find((x) => x.id === 'cnThesis')!;
  const paper = LAYOUT_PRESETS.find((x) => x.id === 'cnPaper')!;
  check(thesis.cleanup.abstractHeadLine && !paper.cleanup.abstractHeadLine, '学位论文预设默认打开，期刊论文预设默认不开');
  const run = async (data: Uint8Array, profile: LayoutProfile, overrides: Record<string, unknown> = {}) => {
    const out = await format(data, profile, overrides);
    const doc = await (await JSZip.loadAsync(out.docx)).file('word/document.xml')!.async('string');
    const ps = [...doc.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map((m) => m[0]);
    return { out, doc, ps, bad: wellFormed(doc) };
  };
  const messy = new Uint8Array(readFileSync(`${root}fixtures/messy-cn.docx`));
  const p0 = await run(messy, paper);
  check(visible(paraWith(p0.doc, '摘要：')).trim().startsWith('摘要：'), '没开：「摘要：」和正文还在同一段');

  const a = await run(messy, thesis);
  const k = a.ps.findIndex((p) => p.includes('TWAbstractHead'));
  check(!a.bad && k >= 0 && visible(a.ps[k]).trim() === '摘要', `插了一段「摘要」标题${a.bad ? ` —— ${a.bad}` : ''}`);
  const next = visible(a.ps[k + 1] ?? '').trim();
  check(!!next && !next.startsWith('摘') && a.ps[k + 1].includes('TWAbstract"'), `后面紧跟摘要正文、段首的「摘要：」去掉了（${next.slice(0, 12)}…）`);
  // 排第二遍：「摘要」已经单独一行，认成摘要标题，不再补
  const again = await run(a.out.docx, thesis);
  check(again.ps.filter((p) => p.includes('TWAbstractHead')).length === 1, '排第二遍：还是只有一行「摘要」');

  // 用户把一段手动标成摘要、前面没有「摘要」二字：补一行
  const body = paras((await analyze(messy)).blocks).find((p) => textOf(p).startsWith('随着城市化'))!;
  const b = await run(messy, thesis, { [body.id]: 'abstract' });
  const j = b.ps.findIndex((p) => p.includes('随着城市化'));
  check(!b.bad && b.ps[j - 1]?.includes('TWAbstractHead') && visible(b.ps[j - 1]).trim() === '摘要'
    && visible(b.ps[j]).trim().startsWith('随着城市化'), '手动标的摘要前面没有「摘要」：补一行，正文原样');

  // 英文摘要、只有标签的一段、紧跟在摘要标题后面的
  const P = (id: number, s: string): LayoutPara => ({ k: 'p', id, auto: 'abstract', why: '', runs: [{ k: 't', s }] } as LayoutPara);
  const heads = abstractHeads([P(1, '摘  要：本文研究……'), P(2, '第二段'), P(3, 'Abstract: This paper…'), P(4, '摘要：'),
    P(5, 'No label here')], (p) => (p.id === 2 || p.id === 5 ? 'abstract' : p.id === 4 ? 'abstractHead' : 'abstract'));
  check(heads.get(1)?.text === '摘  要' && heads.get(1)?.strip === true, '「摘  要：」：标签原样挪上去');
  check(!heads.has(2), '摘要的第二段不再补');
  check(heads.get(3)?.text === 'Abstract' && heads.get(3)?.strip === true, '英文「Abstract:」');
  check(!heads.has(5), '紧跟在摘要标题后面的不补');
  const en = abstractHeads([P(1, 'This study…')], () => 'abstract');
  check(en.get(1)?.text === 'Abstract' && en.get(1)?.strip === false, '没有标签的英文摘要补「Abstract」');
}

// ── 「关键词」三个字单独设格式（keywordsLabel）：段首的「关键词：」换成一个单独设了格式的 run
{
  console.log('\n── 「关键词」三个字');
  const thesis = legacyThesis();
  const messy = new Uint8Array(readFileSync(`${root}fixtures/messy-cn.docx`));
  const kwPara = async (profile: LayoutProfile) => {
    const out = await format(messy, profile, {});
    const doc = await (await JSZip.loadAsync(out.docx)).file('word/document.xml')!.async('string');
    const p = paraWith(doc, '深度学习；');
    const runs = [...p.matchAll(/<w:r>[\s\S]*?<\/w:r>/g)].map((m) => m[0]);
    return { p, first: runs.find((r) => /<w:t[ >]/.test(r)) ?? '', bad: wellFormed(doc) };
  };
  const a = await kwPara(thesis);
  check(!a.bad && /<w:t[^>]*>关键词：<\/w:t>/.test(a.first) && a.first.includes('<w:b/>'),
    `默认：「关键词：」单独一个加粗的 run${a.bad ? ` —— ${a.bad}` : ''}`);
  check(visible(a.p).trim().startsWith('关键词：深度学习') && (visible(a.p).match(/关键词/g) ?? []).length === 1,
    `原来的「关键词：」删掉了，不重复（${visible(a.p).trim().slice(0, 14)}）`);
  check(a.first.includes(`w:eastAsia="${thesis.styles.keywords.cnFont}"`)
    && a.first.includes(`<w:sz w:val="${thesis.styles.keywords.sizePt * 2}"/>`), '字号、字体没单独设：跟关键词内容一样');

  const b = await kwPara({ ...thesis, keywordsLabel: { sizePt: 15, cnFont: '黑体', enFont: null, bold: false, italic: false } });
  check(b.first.includes('w:eastAsia="黑体"') && b.first.includes('<w:sz w:val="30"/>') && b.first.includes('<w:b w:val="0"/>'),
    '单独设成小三黑体、不加粗');

  const apa = LAYOUT_PRESETS.find((x) => x.id === 'enApa')!;
  check(apa.keywordsLabel.italic && !apa.keywordsLabel.bold, 'APA：Keywords: 斜体、不加粗');
  const old = normalizeLayoutProfile({ ...thesis, id: 'custom-1', keywordsLabel: undefined });
  check(old.keywordsLabel.bold && old.keywordsLabel.sizePt === null, '老方案没有这一项：默认加粗、字号跟内容');
  check(normalizeLayoutProfile({ ...thesis, keywordsLabel: undefined }).keywordsLabel.cnFont === '黑体', '基于预设的老方案：照预设（学位论文：黑体）');
  const kept = normalizeLayoutProfile({ ...thesis, keywordsLabel: { sizePt: 15, cnFont: null, enFont: 'Arial', bold: false, italic: true } });
  check(kept.keywordsLabel.sizePt === 15 && kept.keywordsLabel.cnFont === null && kept.keywordsLabel.enFont === 'Arial'
    && !kept.keywordsLabel.bold && kept.keywordsLabel.italic, '存过的设置原样读回来（null = 跟内容）');
}

// ── 页眉（page.header）：奇偶页不同、奇数页章标题（STYLEREF）、偶数页固定文字、从正文开始、下面一条横线
{
  console.log('\n── 页眉');
  const preset = LAYOUT_PRESETS.find((x) => x.id === 'nuistGrad')!;
  // 页码、目录另有用例：这里先不加，只看页眉自己分的节
  const nuist: LayoutProfile = { ...preset, page: { ...preset.page, pageNumber: { ...NO_PAGE_NUMBER }, toc: { ...NO_TOC } } };
  const messy = new Uint8Array(readFileSync(`${root}fixtures/messy-cn.docx`));
  const run = async (data: Uint8Array, profile: LayoutProfile) => {
    const out = await format(data, profile, {});
    const zip = await JSZip.loadAsync(out.docx);
    const read = async (n: string) => (await zip.file(n)?.async('string')) ?? '';
    const doc = await read('word/document.xml');
    const rels = await read('word/_rels/document.xml.rels');
    const rid = (target: string) => new RegExp(`<Relationship\\b[^>]*Target="${target}"[^>]*>`).exec(rels)?.[0].match(/Id="([^"]+)"/)?.[1] ?? null;
    const sects = [...doc.matchAll(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g)].map((m) => ({ xml: m[0], at: m.index! }));
    const ref = (sx: string, kind: 'header' | 'footer', type: string) =>
      new RegExp(`<w:${kind}Reference w:type="${type}" r:id="([^"]+)"/>`).exec(sx)?.[1] ?? null;
    return {
      out, doc, rid, sects, ref, read,
      settings: await read('word/settings.xml'), styles: await read('word/styles.xml'),
      odd: await read('word/headerTW.xml'), even: await read('word/headerTWeven.xml'), blank: await read('word/headerTWblank.xml'),
      bad: wellFormed(doc) ?? wellFormed(await read('word/headerTW.xml')),
    };
  };

  const a = await run(messy, nuist);
  check(!a.bad && !!a.odd && !!a.even && !!a.blank, `生成奇数页、偶数页、空页眉三个部件${a.bad ? ` —— ${a.bad}` : ''}`);
  const h1Name = /<w:style\b[^>]*w:styleId="Heading1"[^>]*>[\s\S]*?<w:name w:val="([^"]+)"/.exec(a.styles)?.[1] ?? '';
  // 按级别引用（STYLEREF 1）：中文版 Word 不认英文样式名「heading 1」，会显示「错误！未定义样式。」
  check(a.odd.includes(' STYLEREF 1 ') && !a.odd.includes('STYLEREF "') && !!h1Name, `奇数页：STYLEREF 1（一级标题，不写样式名）`);
  // 南信大预设重新编章号（第一章），缓存的就是重编后的标题
  check(visible(a.odd).trim() === '第一章　引言', `域的缓存结果是第一章的标题（${visible(a.odd).trim()}）`);
  check(visible(a.even).trim() === '南京信息工程大学博士/硕士学位论文', '偶数页：南京信息工程大学博士/硕士学位论文');
  check(/<w:bottom w:val="single" w:sz="12"/.test(a.odd) && /<w:bottom w:val="single" w:sz="12"/.test(a.even) && !/<w:pBdr>/.test(a.blank),
    '页眉下 1.5 磅实线（空页眉不画）');
  check(a.odd.includes('w:eastAsia="宋体"') && a.odd.includes('<w:sz w:val="18"/>') && a.odd.includes('<w:jc w:val="center"/>'), '小五号宋体居中');
  check(/<w:evenAndOddHeaders\/>/.test(a.settings) && (a.settings.match(/evenAndOddHeaders/g) ?? []).length === 1, 'settings：奇偶页不同');
  const compat = a.settings.indexOf('<w:compat');
  check(compat < 0 || a.settings.indexOf('<w:evenAndOddHeaders') < compat, 'evenAndOddHeaders 排在 compat 前面（schema 顺序）');
  check(a.sects.length === 2 && a.sects[0].at < a.doc.indexOf('引言') && a.doc.indexOf('关键词') < a.sects[0].at,
    `从正文开始：第一章前面分节（${a.sects.length} 节）`);
  const [front, body] = a.sects;
  const R = { odd: a.rid('headerTW.xml'), even: a.rid('headerTWeven.xml'), blank: a.rid('headerTWblank.xml') };
  check(a.ref(front.xml, 'header', 'default') === R.blank && a.ref(front.xml, 'header', 'even') === R.blank, '前面那部分：空页眉');
  check(a.ref(body.xml, 'header', 'default') === R.odd && a.ref(body.xml, 'header', 'even') === R.even, '正文：奇数页章标题、偶数页校名');
  check(!/<w:pgNumType/.test(a.doc), '没开页码：不动页码');

  // 南信大预设原样（目录 + 页码 + 页眉一起）：目录归前面那部分（没页眉、罗马数字），分节符在目录之后、第一章之前
  const full = await run(messy, preset);
  const tocAt = full.doc.indexOf(' TOC \\o');
  // 第一章：段首的目录书签（目录项里的「第一章」是超链接文字，不算）
  const chap = full.doc.search(/<w:bookmarkStart\b[^>]*w:name="_TocTW/);
  check(!full.bad && full.sects.length === 2 && tocAt > 0 && tocAt < full.sects[0].at && full.sects[0].at < chap,
    `南信大预设：目录在分节符前面（前面那部分），第一章在后面（${full.sects.length} 节）`);
  check(full.ref(full.sects[0].xml, 'header', 'default') === full.rid('headerTWblank.xml') && /upperRoman/.test(full.sects[0].xml),
    '目录那部分：空页眉、罗马数字页码');

  // 排第二遍：认回分节符和部件，不多出来
  const again = await run(a.out.docx, nuist);
  check(!again.bad && again.sects.length === 2 && (again.settings.match(/evenAndOddHeaders/g) ?? []).length === 1
    && !(await again.read('word/_rels/document.xml.rels')).includes('rIdTWHeader2'), '排第二遍：还是两节、部件不重复');

  // 同时加页码（从第一章编）：偶数页的页脚也是页码
  const both = await run(messy, { ...nuist, page: { ...nuist.page, pageNumber: { ...NO_PAGE_NUMBER, mode: 'add', from: 'chapter', front: 'upperRoman' } } });
  const fr = both.rid('footerTW.xml');
  check(!both.bad && both.sects.length === 2 && both.ref(both.sects[1].xml, 'footer', 'default') === fr
    && both.ref(both.sects[1].xml, 'footer', 'even') === fr, '加了页码：正文偶数页也有页码页脚');
  check(/w:fmt="upperRoman"/.test(both.sects[0].xml) && /w:fmt="decimal"/.test(both.sects[1].xml), '页码照样前面罗马数字、正文从 1 编');

  // 页码从第一页连续编、页眉从正文开始：分节了，但页码不重新起编
  const cont = await run(messy, { ...nuist, page: { ...nuist.page, pageNumber: { ...NO_PAGE_NUMBER, mode: 'add', from: 'first' } } });
  check(cont.sects.length === 2 && !/w:fmt="upperRoman"/.test(cont.doc) && !/w:start/.test(cont.sects[1].xml),
    '页码从第一页编：前后两节连续编，不重新起编');

  // 不分奇偶、从第一页开始：每页同一个页眉，不分节、不动 settings
  const plain = await run(messy, { ...nuist, page: { ...nuist.page,
    header: { ...nuist.page.header, oddEven: false, from: 'first', odd: { kind: 'text', text: '某某大学学位论文' }, rulePt: 0 } } });
  const pr = plain.rid('headerTW.xml');
  check(plain.sects.length === 1 && plain.ref(plain.sects[0].xml, 'header', 'default') === pr
    && plain.ref(plain.sects[0].xml, 'header', 'even') === pr && !plain.settings.includes('evenAndOddHeaders'),
    '不分奇偶、从第一页开始：一节，每页同一个页眉');
  check(visible(plain.odd).trim() === '某某大学学位论文' && !/<w:pBdr>/.test(plain.odd), '固定文字、不要横线');
  check(normalizeLayoutProfile({ ...nuist, page: { ...nuist.page, header: undefined } }).page.header.mode === 'add'
    && normalizeLayoutProfile({ ...LAYOUT_PRESETS[0], page: { ...LAYOUT_PRESETS[0].page, header: undefined } }).page.header.mode === 'keep',
  '老方案没有页眉这一项：南信大预设补上页眉，其余不动');
}

// ── 每章另起一页（chapterBreak）：一级标题样式上加段前分页；前面已经换页的，这一段写明不分页
{
  console.log('\n── 每章另起一页');
  const thesis = LAYOUT_PRESETS.find((x) => x.id === 'cnThesis')!;
  const paper = LAYOUT_PRESETS.find((x) => x.id === 'cnPaper')!;
  check(thesis.chapterBreak === 'page' && paper.chapterBreak === 'keep', '学位论文预设默认每章另起一页，期刊论文保持原稿');
  const messy = new Uint8Array(readFileSync(`${root}fixtures/messy-cn.docx`));
  const run = async (data: Uint8Array, profile: LayoutProfile) => {
    const out = await format(data, profile, {});
    const zip = await JSZip.loadAsync(out.docx);
    const doc = await zip.file('word/document.xml')!.async('string');
    const styles = await zip.file('word/styles.xml')!.async('string');
    const h1 = /<w:style\b[^>]*w:styleId="Heading1"[^>]*>[\s\S]*?<\/w:style>/.exec(styles)?.[0] ?? '';
    return { out, doc, h1, bad: wellFormed(doc) ?? wellFormed(styles) };
  };
  const a = await run(messy, thesis);
  check(!a.bad && a.h1.includes('<w:pageBreakBefore/>'), `一级标题样式上有段前分页${a.bad ? ` —— ${a.bad}` : ''}`);
  const breaks = (x: string) => (x.match(/<w:br\b[^>]*w:type="page"/g) ?? []).length;
  const orig = await (await JSZip.loadAsync(messy)).file('word/document.xml')!.async('string');
  check(breaks(a.doc) === breaks(orig), `没有多插分页符（${breaks(orig)} → ${breaks(a.doc)}）`);
  check(!paraWith(a.doc, '引言').includes('w:pageBreakBefore'), '第一章前面不是分页符：靠样式换页，段落上不写');
  const b = await run(messy, paper);
  check(!b.h1.includes('<w:pageBreakBefore'), '保持原稿：原样式上没有就不加');

  // 原稿第一章前手插了分页符：这一段写明不分页，免得两次换页出白纸
  const zip = await JSZip.loadAsync(messy);
  const src = await zip.file('word/document.xml')!.async('string');
  const intro = paraWith(src, '引言');
  zip.file('word/document.xml', src.replace(intro, `<w:p><w:r><w:br w:type="page"/></w:r></w:p>${intro}`));
  const withBreak = new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
  const c = await run(withBreak, { ...thesis, page: { ...thesis.page, toc: { ...NO_TOC } } });
  check(!c.bad && paraWith(c.doc, '引言').includes('<w:pageBreakBefore w:val="0"/>') && c.doc.includes('<w:br w:type="page"/>'),
    '章前已经有手插的分页符：手插的留着，这一章写明不再分页');
  // WPS 存的稿子每段都写着「段前分页 / 与下段同页 / 段中不分行 = 关」：会盖住样式上的每章另起一页、标题与下段同页
  const wz = await JSZip.loadAsync(messy);
  const wsrc = await wz.file('word/document.xml')!.async('string');
  const OFF = '<w:keepNext w:val="0"/><w:keepLines w:val="0"/><w:pageBreakBefore w:val="0"/>';
  wz.file('word/document.xml', wsrc
    .replace(/<w:p>(?!<w:pPr)/g, `<w:p><w:pPr>${OFF}</w:pPr>`)
    .replace(/<w:pPr>(?!<w:keepNext w:val="0")/g, `<w:pPr>${OFF}`));
  const wps = new Uint8Array(await wz.generateAsync({ type: 'uint8array' }));
  const e = await run(wps, { ...thesis, page: { ...thesis.page, toc: { ...NO_TOC } } });
  const h2 = paraWith(e.doc, '研究方法');
  check(!e.bad && !/w:pageBreakBefore w:val="0"/.test(h2) && !/w:keepNext w:val="0"/.test(h2),
    'WPS 写死的「段前分页 / 与下段同页 = 关」：标题上去掉，跟着样式另起一页、与下段同页');
  check(/w:keepNext w:val="0"/.test(paraWith(e.doc, '随着城市化')), '正文段落上的「关」照旧（样式本来也不开）');
  const f = await run(wps, { ...paper, page: { ...paper.page, toc: { ...NO_TOC } } });
  check(/w:pageBreakBefore w:val="0"/.test(paraWith(f.doc, '研究方法')), '没开每章另起一页（保持原稿）：段前分页的「关」留着');

  // 新目录插在手插的分页符和第一章中间：第一章照样要另起一页（不然和目录挤一页）
  const d = await run(withBreak, thesis);
  check(!d.bad && !paraWith(d.doc, '引言').includes('w:val="0"'), '章前有分页符、但新目录插在中间：第一章照样另起一页');
  check(normalizeLayoutProfile({ ...thesis, chapterBreak: undefined }).chapterBreak === 'page'
    && normalizeLayoutProfile({ ...paper, chapterBreak: undefined }).chapterBreak === 'keep', '老方案没有这一项：照预设');
}

// ── 图表题编号（captionNumbering）：段首的「图3」「表1」按章重编；续表跟上一张表；题注域不动
{
  console.log('\n── 图表题编号');
  const P = (id: number, role: BlockRole, s: string, extra: Partial<LayoutPara> = {}): LayoutPara =>
    ({ k: 'p', id, auto: role, why: '', runs: [{ k: 't', s }], ...extra } as LayoutPara);
  const blocks = [
    P(1, 'h1', '第一章 绪论'), P(2, 'figureCaption', '图 5 流程图'), P(3, 'tableCaption', '表3 参数'),
    P(4, 'tableCaption', '续表3 参数'), P(5, 'figureCaption', '图6 结构', { numField: 1 }),
    P(6, 'h1', '第二章 方法'), P(7, 'figureCaption', 'Figure 9. Result'), P(8, 'tableCaption', '表 4　对比'),
  ];
  const roleOf = (p: LayoutPara) => p.auto;
  const dash = captionLabels(blocks, roleOf, 'chapterDash');
  check(dash.get(2) === '图1-1' && dash.get(3) === '表1-1' && dash.get(4) === '续表1-1', '按章：图1-1、表1-1，续表跟上一张表同号');
  check(!dash.has(5) && dash.get(7) === 'Figure 2-1' && dash.get(8) === '表2-1', '题注域不换但占号；第二章从 1 重新编；英文加空格');
  const seq = captionLabels(blocks, roleOf, 'seq');
  check(seq.get(2) === '图1' && seq.get(7) === 'Figure 3' && seq.get(8) === '表2', '全文连续：图1 … 图3、表2');
  check(captionLabels(blocks, roleOf, 'chapterDot', 3).get(8) === '表4.1', '按章加点、起始章号 3：第二章是第 4 章');
  check(captionLabels(blocks, roleOf, 'keep').size === 0, '保持原样：一个都不换');

  const nuist = LAYOUT_PRESETS.find((x) => x.id === 'nuistGrad')!;
  check(nuist.captionNumbering === 'chapterDash' && LAYOUT_PRESETS[0].captionNumbering === 'keep', '南信大预设默认图1-1，其余保持原样');
  const messy = new Uint8Array(readFileSync(`${root}fixtures/messy-cn.docx`));
  const run = async (data: Uint8Array, profile: LayoutProfile) => {
    const out = await format(data, profile, {});
    const doc = await (await JSZip.loadAsync(out.docx)).file('word/document.xml')!.async('string');
    return { doc, bad: wellFormed(doc) };
  };
  // 样例：图1、表1 都在「2 研究方法」里
  const a = await run(messy, nuist);
  const fig = visible(paraWith(a.doc, '模型结构示意图')).trim();
  const tab = visible(paraWith(a.doc, '不同方法')).trim();
  check(!a.bad && fig.startsWith('图2-1') && !/图\s*1\b/.test(fig), `图题：${fig}`);
  check(tab.startsWith('表2-1'), `表题：${tab}`);
  const b = await run(messy, { ...nuist, captionNumbering: 'keep' });
  check(visible(paraWith(b.doc, '模型结构示意图')).trim().startsWith('图1'), '保持原样：图1 不动');

  // 图题的编号是 Word 题注域（SEQ）：不动，域原样留着
  const zip = await JSZip.loadAsync(messy);
  const src = await zip.file('word/document.xml')!.async('string');
  const old = paraWith(src, '模型结构示意图');
  const seqPara = '<w:p><w:r><w:t>图</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
    + '<w:r><w:instrText xml:space="preserve"> SEQ 图 \\* ARABIC </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
    + '<w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t xml:space="preserve"> 模型结构示意图</w:t></w:r></w:p>';
  zip.file('word/document.xml', src.replace(old, seqPara));
  const withSeq = new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
  const cap = paras((await analyze(withSeq)).blocks).find((p) => textOf(p).includes('模型结构示意图'));
  check(cap?.numField === 1, '解析：认出编号是域');
  const c = await run(withSeq, nuist);
  const cp = paraWith(c.doc, '模型结构示意图');
  check(!c.bad && cp.includes('SEQ 图') && visible(cp).trim().startsWith('图1') && visible(paraWith(c.doc, '不同方法')).trim().startsWith('表2-1'),
    '题注域的图题原样（域还在），手打的表题照样重编');
}

// ── 从模板提取：先认论文类型，再逐项认（写明的 > 示范的 > 通用模板），说明文档只认条文
{
  console.log('\n── 从模板逐项提取');
  const messy = new Uint8Array(readFileSync(`${root}fixtures/messy-cn.docx`));
  /** 换掉正文：一段一句（保留原来的分节符），做成一份「说明文档」 */
  const specDocx = async (lines: string[]) => {
    const zip = await JSZip.loadAsync(messy);
    const src = await zip.file('word/document.xml')!.async('string');
    const sect = /<w:sectPr\b[\s\S]*?<\/w:sectPr>\s*<\/w:body>/.exec(src)![0];
    const esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;');
    const body = lines.map((t) => `<w:p><w:r><w:t xml:space="preserve">${esc(t)}</w:t></w:r></w:p>`).join('');
    zip.file('word/document.xml', src.replace(/<w:body>[\s\S]*<\/w:body>/, `<w:body>${body}${sect}`));
    return new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
  };
  const spec = await specDocx([
    '某某大学研究生学位论文撰写规范',
    '1.题目：小二号宋体加粗居中。',
    '正文：首行缩进，内文用小四号宋体字，1.5倍行间距。',
    '2.一级标题（章目）：小三号宋体加粗居中。二级标题（节）：四号宋体加粗居左。',
    '表格文字：可用小五号宋体，居中（或居左）。表题、图题用5号宋体。图、表中有附注，采用英文小写字母顺序编号。',
    '有页眉时，上页边距为2.1 cm，下、左、右页边距为2.5 cm；无页眉时，上、下、左、右页边距均为2.5 cm。',
    '页眉标注从论文的主体部分（绪论、正文、结论）开始。页眉分奇、偶页标注，小五号宋体居中。其中偶数页的页眉为“某某大学博士/硕士学位论文”；奇数页的页眉为章序及章标题。在版心上边线加一行1.5磅粗的实线。',
    '论文页码从主体部分（绪论、正文、结论）开始，页码从1开始，页码位于页脚居中。',
    '摘要、目录用五号大写罗马数字连续编码。',
    '公式序号按章编排，如：第1章第1个公式的序号为“（1-1）”。',
    '图号按章编排，如第1章第1图的图号为“图1-1”等。',
    '表格一般采用三线表，不加左、右边线。',
    '论文主体分章节撰写，每章应另起一页。',
    '三级标题的层次，建议按章（如“第一章”）、节（如“1.1”）、条（如“1.1.1”）的格式编写。',
    '所引文献序号用小4号Times New Roman体、以上角标形式置于方括号中。',
    '摘要题头应居中，字样如下：',
    '摘    要（小2号黑体）',
    '然后隔行书写摘要的文字部分（小4号宋体、1.5倍行间距）。',
    '小4号黑体    关键词3～5个，小4号宋体',
    '博士学位论文书脊用小三号仿宋字体自上而下字样分别为：论文题目、作者姓名。',
  ]);
  const r = await template(spec, '某某大学研究生学位论文撰写规范.docx');
  const p = r.profile;
  const S = p.styles;
  const it = (label: string) => r.report.items?.find((x) => x.label === label);
  check(r.report.kind === 'thesis' && r.report.specDoc === true && r.report.base === '中文学位论文（通用）', '认出：学位论文、说明文档，没认出来的照「中文学位论文（通用）」');
  check(S.title.sizePt === 18 && S.title.cnFont === '宋体' && S.title.bold && S.title.align === 'center', `题目：小二宋体加粗居中，不被书脊那句带成仿宋（${S.title.sizePt} ${S.title.cnFont}）`);
  check(S.body.sizePt === 12 && S.body.lineHeight === 1.5 && S.body.firstLineIndentChars === 2 && S.body.align === 'justify',
    `正文：小四、1.5 倍、首行缩进 2 字，对齐不被「页码……居中」带偏（${S.body.align}）`);
  check(S.h1.sizePt === 15 && S.h1.bold && S.h1.align === 'center' && S.h2.sizePt === 14 && S.h2.align === 'left', '一级小三居中、二级四号居左');
  check(S.figureCaption.sizePt === 10.5 && S.tableCaption.sizePt === 10.5 && S.tableText.sizePt === 9, '「5号」图表题、小五表格文字');
  check(S.abstractHead.sizePt === 18 && S.abstractHead.cnFont === '黑体' && S.abstractHead.align === 'center', '摘要题头：小2号黑体、居中');
  check(S.abstract.sizePt === 12 && S.abstract.lineHeight === 1.5, '摘要正文：括注前面那半句说的是摘要');
  check(p.keywordsLabel.cnFont === '黑体' && p.keywordsLabel.sizePt === 12 && S.keywords.cnFont === '宋体', '「关键词：」黑体小四，关键词内容宋体');
  check(p.page.marginTopCm === 2.1 && p.page.marginBottomCm === 2.5 && it('纸张与页边距')?.source === 'spec', '页边距：有页眉时那一句（上 2.1）');
  const H = p.page.header;
  check(H.mode === 'add' && H.oddEven && H.odd.kind === 'chapter' && H.even.text === '某某大学博士/硕士学位论文' && H.from === 'body'
    && H.sizePt === 9 && H.rulePt === 1.5, `页眉：奇数页章标题、偶数页校名、从正文开始、小五、1.5 磅线（${JSON.stringify(H.odd)}）`);
  const PN = p.page.pageNumber;
  check(PN.mode === 'add' && PN.from === 'chapter' && PN.front === 'upperRoman' && PN.align === 'center', '页码：从正文编，前面大写罗马数字，居中');
  check(p.equation.numbering === 'chapterDash' && p.captionNumbering === 'chapterDash', '公式 (1-1)、图表 图1-1：附注的「顺序编号」不算');
  check(p.table.mode === 'threeLine' && p.chapterBreak === 'page', '三线表、每章另起一页');
  check(p.headings.mode === 'renumber' && p.headings.style === 'chapterCn', '章节编号：统一重编成「第一章」');
  check(p.references.citeSup === 'on' && it('正文引用标号')?.source === 'spec', '引用标号上角标');
  check(it('页眉')?.text?.includes('页眉') === true, '每一项都带着依据的原话');

  // 期刊模板（批注 + 示范段落）
  const jt = await template(new Uint8Array(readFileSync(`${root}fixtures/journal-template-cn.docx`)), 'journal-template-cn.docx');
  check(jt.report.kind === 'journal' && jt.report.specDoc === false && jt.report.base === '中文论文（通用）', '期刊投稿模板：照「中文论文（通用）」、看示范段落');

  // 学位论文模板自己设好的页眉页码：拿南信大方案排出来的文档当模板，再提取回来
  const nuist = LAYOUT_PRESETS.find((x) => x.id === 'nuistGrad')!;
  const made = (await format(messy, nuist, {})).docx;
  const back = await template(made, '某某大学学位论文模板.docx');
  const BH = back.profile.page.header;
  check(back.report.kind === 'thesis' && !back.report.specDoc && BH.mode === 'add' && BH.oddEven && BH.odd.kind === 'chapter'
    && BH.even.text === nuist.page.header.even.text && BH.from === 'body' && BH.rulePt === nuist.page.header.rulePt,
  `模板自带的页眉：奇偶页、章标题域、校名、从正文开始、横线（${JSON.stringify(BH)}）`);
  const BP = back.profile.page.pageNumber;
  check(BP.mode === 'add' && BP.from === 'chapter' && BP.front === 'upperRoman', '模板自带的页码：前面罗马数字、正文从第一章编');
  check(back.report.items?.find((x) => x.label === '页眉')?.source === 'sample', '出处标成「示范」');
}

// ── 公式图片（截图贴进来的公式）：不当成图片，也不当成正文
{
  console.log('\n── 公式图片');
  const messy = new Uint8Array(readFileSync(`${root}fixtures/messy-cn.docx`));
  const zip = await JSZip.loadAsync(messy);
  let src = await zip.file('word/document.xml')!.async('string');
  const EMU = 12700;
  // 样例里那张图（rId9）换个尺寸再用
  const pic = (w: number, h: number) => `<w:r><w:drawing><wp:inline xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><wp:extent cx="${w * EMU}" cy="${h * EMU}"/><wp:docPr id="77" name="Picture 77"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="eq.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId9"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  const t = (x: string) => `<w:r><w:t xml:space="preserve">${x}</w:t></w:r>`;
  const P = (inner: string) => `<w:p>${inner}</w:p>`;
  const tab = '<w:r><w:tab/></w:r>';
  const block = [
    P(t('甲式的表达式为：')), P(pic(180, 30)), P(t('式中：x 为输入。')),
    P(pic(180, 30) + tab + t('(2)')),
    P(t('乙式为：')), P(pic(200, 36) + tab + t('（2-1）')),
    P(t('丙图如下。')), P(pic(300, 60)), P(t('图9 一张扁长的流程图')),
    P(t('丁图没有图题。')), P(pic(216, 150)),
  ].join('');
  const at = src.indexOf('<w:p', src.indexOf('2 研究方法'));
  src = src.slice(0, at) + block + src.slice(at);
  zip.file('word/document.xml', src);
  const data = new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
  const ps = paras((await analyze(data)).blocks);
  const after = (needle: string) => ps[ps.findIndex((p) => textOf(p).startsWith(needle)) + 1];
  check(after('甲式')?.auto === 'equation', `单独一张扁长小图、后面是「式中」：公式（${after('甲式')?.why}）`);
  const withNo = ps.find((p) => p.runs.some((r) => r.k === 'img') && /\(2\)/.test(textOf(p)));
  check(withNo?.auto === 'equation', '图片 + (2)：公式');
  check(after('乙式')?.auto === 'equation', '图片 + （2-1）：公式');
  check(after('丙图')?.auto === 'figure', '扁长的图、后面跟着图题：还是图');
  check(after('丁图')?.auto === 'figure', '高的图、没有图题：还是图');
  check(ps.find((p) => textOf(p).startsWith('图1'))?.auto === 'figureCaption'
    && ps[ps.findIndex((p) => textOf(p).startsWith('图1')) - 1]?.auto === 'figure', '样例原来那张图照旧');

  // 导出：按章编号时，公式图片留着、编号换成 (2-x)、右对齐
  const nuist = LAYOUT_PRESETS.find((x) => x.id === 'nuistGrad')!;
  const out = await format(data, { ...nuist, page: { ...nuist.page, toc: { ...NO_TOC } } }, {});
  const doc = await (await JSZip.loadAsync(out.docx)).file('word/document.xml')!.async('string');
  const eq = paraWith(doc, 'name="Picture 77"');
  check(wellFormed(doc) === null && eq.includes('<w:drawing>') && /\(2-\d\)/.test(visible(eq)) && eq.includes('w:val="right"'),
    `导出：公式图片留着、编号按章重编并右对齐（${visible(eq).trim()}）`);
}

// ── 手打目录紧挨着正文（2026-10 用户那本《审计理论与实务前沿》）：
// 第一章标题在附录索引里又写了一遍、每章都有「研究背景」，以前会被当成目录行吞进来，生成目录时一起删掉；
// 附录里按章分组的「第一章 ……」也不能当成新的一章
{
  console.log('\n── 手打目录紧挨正文');
  const zip = await JSZip.loadAsync(new Uint8Array(readFileSync(`${root}fixtures/messy-cn.docx`)));
  const src = await zip.file('word/document.xml')!.async('string');
  const t = (x: string) => `<w:r><w:t xml:space="preserve">${x}</w:t></w:r>`;
  const P = (x: string, outline?: number) =>
    `<w:p>${outline === undefined ? '' : `<w:pPr><w:outlineLvl w:val="${outline}"/></w:pPr>`}${t(x)}</w:p>`;
  const body = '这一段是正文，写得比较长，用来说明本章要讨论的问题和研究的思路。';
  const blocks = [
    P('书名'), P('目录', 0),
    P('第一章 绪论', 1), P('• 研究背景'), P('• 本章小结'),
    P('第二章 研究方法', 1), P('• 研究背景'), P('• 本章小结'),
    P('上篇 理论', 0), P('第一章 绪论', 0), P('研究背景', 1), P(body), P('本章小结', 1), P(body),
    P('第二章 研究方法', 0), P('研究背景', 1), P(body), P('本章小结', 1), P(body),
    P('附录 图表索引', 0), P('一、图目录'), P('第一章 绪论'), P('图1-1 研究框架'), P('第二章 研究方法'), P('图2-1 技术路线'),
  ].join('');
  const start = src.indexOf('>', src.indexOf('<w:body')) + 1;
  zip.file('word/document.xml', src.slice(0, start) + blocks + src.slice(src.lastIndexOf('<w:sectPr')));
  const data = new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));

  const ps = paras((await analyze(data)).blocks);
  const all = (s: string) => ps.filter((p) => textOf(p) === s);
  check(all('第一章 绪论').map((p) => p.auto).join() === 'keep,h1,body',
    `目录行 / 正文章标题 / 附录分组行：${all('第一章 绪论').map((p) => `${p.auto}（${p.why}）`).join(' · ')}`);
  check(ps.find((p) => textOf(p) === '上篇 理论')?.auto !== 'keep' && all('研究背景').every((p) => p.auto !== 'keep'),
    '目录到「• 本章小结」为止，「上篇」和正文里的小标题不算目录行');

  const base = LAYOUT_PRESETS.find((x) => x.id === 'cnPaper')!;
  const out = await format(data, { ...base, page: { ...base.page, toc: { ...base.page.toc, mode: 'add', levels: 3, title: '目录' } } }, {});
  const doc = await (await JSZip.loadAsync(out.docx)).file('word/document.xml')!.async('string');
  const texts = [...doc.matchAll(/<w:p[ >].*?<\/w:p>/gs)].map((m) => visible(m[0]).trim());
  const bodyAt = texts.indexOf('上篇 理论', texts.lastIndexOf('• 本章小结') + 1);
  check(wellFormed(doc) === null && !texts.includes('• 本章小结') && bodyAt >= 0
    && texts[bodyAt + 1] === '第一章 绪论' && texts[bodyAt + 2] === '研究背景',
    '生成目录：旧目录换掉，正文的「上篇」「第一章」「研究背景」都还在');
}

// ── WPS 存的英文稿套 MDPI（2026-10 用户的稿子）：每段都带「不编号」numId 0、对齐网格、首行缩进。
// 以前 numId 0 和首行缩进原样留着，WPS / LibreOffice 把正文左缩进清零，一半段落顶格；
// 节上的行网格让 Palatino 的替身字体每行占两格，行距翻倍；字体表里没有 Palatino Linotype，WPS 退回黑体
{
  console.log('\n── WPS 英文稿套 MDPI');
  const zip = await JSZip.loadAsync(new Uint8Array(readFileSync(`${root}fixtures/messy-cn.docx`)));
  const src = await zip.file('word/document.xml')!.async('string');
  const wps = '<w:pPr><w:widowControl w:val="0"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr>'
    + '<w:snapToGrid/><w:ind w:firstLine="420" w:firstLineChars="200"/></w:pPr>';
  const P = (x: string) => `<w:p>${wps}<w:r><w:t xml:space="preserve">${x}</w:t></w:r></w:p>`;
  const body = 'Urban green innovation is an important engine for achieving green economic transformation and high-quality development, and the effects of different policy instrument mixes must be systematically weighed.';
  const blocks = [P('Research on the Driving Paths of Urban Green Innovation Efficiency'), P('1 Introduction'), P(body), P(body), P('2 Research Design'), P(body)].join('');
  const start = src.indexOf('>', src.indexOf('<w:body')) + 1;
  zip.file('word/document.xml', src.slice(0, start) + blocks + src.slice(src.lastIndexOf('<w:sectPr')));
  const data = new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));

  const out = await JSZip.loadAsync((await format(data, LAYOUT_PRESETS.find((x) => x.id === 'mdpi')!, {})).docx);
  const doc = await out.file('word/document.xml')!.async('string');
  const styles = await out.file('word/styles.xml')!.async('string');
  const fonts = await out.file('word/fontTable.xml')?.async('string');
  check(!/<w:numId w:val="0"\/>/.test(doc), '原稿的「不编号」去掉了（WPS 里不再把左缩进清零）');
  check(!/<w:ind w:firstLine/.test(doc), '原稿只写首行缩进的 w:ind 去掉了，缩进全听样式');
  check(!/<w:snapToGrid\/>/.test(doc) && /w:styleId="TWBody".*?<w:snapToGrid w:val="0"\/>.*?<\/w:style>/s.test(styles),
    '英文稿：段落上的「对齐网格」去掉，样式上关掉');
  check(!fonts || /<w:font w:name="Palatino Linotype"><w:altName w:val="Palatino"\/>.*?<w:family w:val="roman"\/>/.test(fonts),
    '字体表登记了 Palatino Linotype（衬线体，替身 Palatino）');
}

// ── 页码「从第一章编」从哪一段开始（shared 的 pageStartAt，预览和导出共用）
{
  console.log('\n── 页码从第一章编');
  let id = 0;
  const P = (role: BlockRole, s: string): LayoutPara => ({ k: 'p', id: ++id, auto: role, why: '', runs: [{ k: 't', s }] } as LayoutPara);
  const roleOf = (p: LayoutPara) => p.auto;
  const name = (blocks: LayoutBlock[], at: number | null) => (at === null ? '（从第一页编）' : textOf(blocks.find((b) => b.k === 'p' && b.id === at) as LayoutPara));
  // 用户那本书：封面书名、副标题、内容摘要、前言、上篇、第一章
  const book = [P('h1', '审计理论与实务前沿'), P('h4', '研究生教材 · 全一册'), P('h1', '内容摘要'), P('body', '摘要正文'),
    P('h1', '前言'), P('body', '前言正文'), P('h1', '上篇 审计前沿理论'), P('h1', '第一章 审计需求与审计市场前沿理论'), P('body', '正文')];
  const a = pageStartAt(book, roleOf, 'chapter');
  check(name(book, a) === '第一章 审计需求与审计市场前沿理论', `书：跳过封面书名、副标题、摘要、前言、篇名，从第一章编（${name(book, a)}）`);
  // 论文开头就是第一章：没有「前面那部分」，照旧从第一页编
  const bare = [P('h1', '第1章 绪论'), P('body', '正文'), P('h1', '第2章 方法')];
  check(pageStartAt(bare, roleOf, 'chapter') === null, '开头就是第 1 章：从第一页编');
  // 常见学位论文：题目 → 摘要 → 1 绪论
  const thesis = [P('title', '论文题目'), P('h1', '摘要'), P('body', '摘要正文'), P('h1', '1 绪论'), P('body', '正文')];
  check(name(thesis, pageStartAt(thesis, roleOf, 'chapter')) === '1 绪论', '学位论文：从「1 绪论」编');
  // 只有篇没有章：退回第一个篇名
  const parts = [P('h1', '目录前言'), P('body', '内容'), P('h1', '第一篇 总论'), P('body', '正文'), P('h1', '第二篇 分论')];
  check(name(parts, pageStartAt(parts, roleOf, 'chapter')) === '第一篇 总论', '只有篇没有章：从第一篇编');
}

// ── 封面与声明页：整块原样保留（spike/layout/make_cover_fixture.py）
{
  console.log('\n── 封面');
  /** 正文里顶层的段落和表格，按顺序（样例里没有嵌套表格） */
  const topBlocks = (xml: string) => xml.slice(xml.indexOf('<w:body>')).match(/<w:p[ >][\s\S]*?<\/w:p>|<w:p\/>|<w:tbl>[\s\S]*?<\/w:tbl>/g) ?? [];
  const docXml = async (b: Uint8Array) => (await JSZip.loadAsync(b)).file('word/document.xml')!.async('string');
  const thesisPreset = LAYOUT_PRESETS.find((x) => x.id === 'cnThesis')!;
  // 不加页码、页眉、目录，也不统一纸张与页边距：封面不用单独分节，整块一个字节都不改
  const legacy = legacyThesis();
  const plain: LayoutProfile = { ...legacy, page: { ...legacy.page, apply: false } };
  const SECT = /<w:sectPr\b[\s\S]*?<\/w:sectPr>/;
  /** 导出件里第一个分节符之后的那几个分节符，以及每个分节符的页脚里有没有页码域 */
  const sections = async (b: Uint8Array) => {
    const zip = await JSZip.loadAsync(b);
    const xml = await zip.file('word/document.xml')!.async('string');
    const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
    const target = (id: string) => /Target="([^"]+)"/.exec([...rels.matchAll(/<Relationship\b[^>]*>/g)].map((m) => m[0])
      .find((t) => t.includes(`Id="${id}"`)) ?? '')?.[1] ?? '';
    return Promise.all([...xml.matchAll(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g)].map(async ([x]) => {
      const rid = /<w:footerReference w:type="default" r:id="([^"]+)"/.exec(x)?.[1];
      const footer = rid ? await zip.file(`word/${target(rid)}`)!.async('string') : '';
      return { xml: x, pageField: /PAGE/.test(footer) };
    }));
  };

  // 学位论文：封面后面没有分页符，直接接加粗的题目
  const thesis = new Uint8Array(readFileSync(`${root}fixtures/cover-thesis.docx`));
  const ps = paras((await analyze(thesis)).blocks);
  const at = ps.findIndex((p) => textOf(p).startsWith('顾及水'));
  // 封面到日期那一段为止；后面没有分页符，日期后面的空段不算封面（导出时补分页，空段留在封面里可能被挤成一张白纸）
  const end = ps.findIndex((p) => textOf(p).startsWith('二〇二')) + 1;
  check(end > 0 && ps.slice(0, end).every((p) => p.auto === 'keep' && p.why === '封面，保持原样')
    && ps.slice(end, at).every((p) => p.empty && p.auto === 'body'),
    `学位论文：开头 ${end} 段（含空段、填写项、日期）都认成封面，后面的空段不算`);
  check(!!ps[end - 1]?.pageAfter, '学位论文：封面后面没有分页符 —— 封面最后一段带 pageAfter，预览在这里换页');
  check(ps[at]?.auto === 'title', `学位论文：封面后面的加粗短句是题目（实际 ${ps[at]?.auto}）`);
  check(ps.find((p) => textOf(p).startsWith('摘要：'))?.auto === 'abstract', '学位论文：摘要照常认');
  const src = topBlocks(await docXml(thesis));
  const outXml = await docXml((await format(thesis, plain, {})).docx);
  const out = topBlocks(outXml);
  check(wellFormed(outXml) === null && src.slice(0, end).every((x, i) => out[i] === x), '学位论文：导出后封面每段一个字节都没改');
  // 日期后面的空段按「删多余空行」删掉了，紧跟封面的就是题目，它另起一页
  check(visible(out[end]).startsWith('顾及水') && /<w:pageBreakBefore\/>/.test(out[end]),
    '学位论文：导出时封面后面的题目补了段前分页（封面单独占一页）');
  // 加页码（从第一章编、前面那部分罗马数字）：封面单独一节、页脚是空的，摘要那一节从 Ⅰ 编、「下一页」开始（换页靠分节符，题目不再补段前分页）
  const numbered = (await format(thesis, thesisPreset, {})).docx;
  const nout = topBlocks(await docXml(numbered));
  const [coverSect, frontSect] = await sections(numbered);
  check(src.slice(0, end - 1).every((x, i) => nout[i] === x) && nout[end - 1].replace(SECT, '') === src[end - 1]
    && SECT.test(nout[end - 1]) && !coverSect.pageField,
    '学位论文（加页码）：封面最后一段只多了一个分节符，封面那一节页脚里没有页码');
  // 封面那一节的纸张、页边距照原稿（python-docx 默认上下 1 英寸、左右 1.25 英寸），后面各节按模板
  const mar = (x: string) => /<w:pgMar [^>]*w:top="(\d+)"[^>]*w:left="(\d+)"|<w:pgMar [^>]*w:left="(\d+)"[^>]*w:top="(\d+)"/.exec(x);
  const srcMar = mar((await docXml(thesis)).match(SECT)![0]);
  const cm = mar(coverSect.xml);
  const fm = mar(frontSect.xml);
  check(!!srcMar && !!cm && !!fm && cm[0] === srcMar[0] && fm[0] !== srcMar[0],
    `学位论文（加页码）：封面那一节保留原稿的页边距（${cm?.[0]}），后面按模板（${fm?.[0]}）`);
  check(!!frontSect && frontSect.pageField && /w:fmt="upperRoman"[^>]*w:start="1"|w:start="1"[^>]*w:fmt="upperRoman"/.test(frontSect.xml)
    && !/<w:type w:val="continuous"\/>/.test(frontSect.xml) && visible(nout[end]).startsWith('顾及水') && !/<w:pageBreakBefore\/>/.test(nout[end]),
    '学位论文（加页码）：封面后面那一节从 Ⅰ 编、下一页开始，题目不再补段前分页');
  // 不加页码，但统一纸张与页边距：封面也单独一节（保留原稿的页边距），换页靠分节符
  const applied = (await format(thesis, legacy, {})).docx;
  const [aCover, aBody] = await sections(applied);
  const aout = topBlocks(await docXml(applied));
  check(!!aBody && mar(aCover.xml)?.[0] === srcMar?.[0] && mar(aBody.xml)?.[0] !== srcMar?.[0] && SECT.test(aout[end - 1])
    && !/<w:pageBreakBefore\/>/.test(aout[end]),
    '学位论文（不加页码、统一页边距）：封面单独一节保留原稿页边距，题目靠分节符换页');
  const keepNext = await docXml((await format(thesis, plain, Object.fromEntries(
    ps.filter((p) => textOf(p).startsWith('顾及水')).map((p) => [p.id, 'keep'])))).docx);
  const kn = topBlocks(keepNext)[end];
  check(/^<w:p\b[^>]*><w:pPr><w:pageBreakBefore\/><w:jc /.test(kn) && kn.replace('<w:pageBreakBefore/>', '') === src[at],
    '学位论文：封面后面那段保持原样时，只补一个段前分页，别的一个字节不动');

  // 课程论文：填写项靠空格隔开、学号学院排在表格里；封面后面一页「郑重声明」
  const course = new Uint8Array(readFileSync(`${root}fixtures/cover-course.docx`));
  const cs = paras((await analyze(course)).blocks);
  const by = (prefix: string) => cs.find((p) => textOf(p).startsWith(prefix));
  const decl = cs.findIndex((p) => textOf(p).startsWith('郑'));
  const title = cs.findIndex((p) => textOf(p).startsWith('数字化转型'));
  check(decl > 0 && cs.slice(0, decl).every((p) => p.auto === 'keep' && p.why === '封面，保持原样'),
    '课程论文：封面（含表格里的学号、学院）都认成封面');
  check(title > decl && cs.slice(decl, title).every((p) => p.auto === 'keep' && p.why === '声明页，保持原样'),
    '课程论文：「郑重声明」到签名栏认成声明页');
  check(cs[title]?.auto === 'title' && by('张三 2025')?.auto === 'author', '课程论文：声明页后面的题目、作者照常认');
  // 封面上 20pt 加粗的「课程论文」不再参与小标题定级：正文里 16pt 的加粗短句是一级
  check(by('理论分析')?.auto === 'h1', `课程论文：正文的加粗小标题定一级（实际 ${by('理论分析')?.auto}）`);
  const csrc = topBlocks(await docXml(course));
  const coutXml = await docXml((await format(course, plain, {})).docx);
  const cout = topBlocks(coutXml);
  const n = csrc.findIndex((x) => visible(x).startsWith('数字化转型'));
  check(wellFormed(coutXml) === null && n > 0 && csrc.slice(0, n).every((x, i) => cout[i] === x),
    '课程论文：导出后封面、表格（不画成三线表）、声明页一个字节都没改');
  // 加页码：声明页最后一段（签名栏）段尾的分页符换成分节符，后面的题目段前分页；封面、声明页两页都不编页码
  const cnum = (await format(course, thesisPreset, {})).docx;
  const cnout = topBlocks(await docXml(cnum));
  const [cCover] = await sections(cnum);
  const PAGE_BR = /<w:br w:type="page"\/>/;
  check(csrc.slice(0, n - 1).every((x, i) => cnout[i] === x) && SECT.test(cnout[n - 1]) && !PAGE_BR.test(cnout[n - 1])
    // 签名栏原来没有段落属性：补的是只装着分节符的 <w:pPr>
    && cnout[n - 1].replace(SECT, '').replace('<w:pPr></w:pPr>', '') === csrc[n - 1].replace(PAGE_BR, '') && !cCover.pageField
    && !/<w:pageBreakBefore\/>/.test(cnout[n]),
    '课程论文（加页码）：签名栏的分页符换成分节符，封面和声明页那一节没有页码');

  // 没有封面的稿子不受影响
  for (const name of ['messy-cn.docx', 'journal-template-cn.docx', 'toc-word.docx', 'messy-en.docx']) {
    const r = paras((await analyze(new Uint8Array(readFileSync(`${root}fixtures/${name}`)))).blocks);
    check(!r.some((p) => p.why === '封面，保持原样' || p.why === '声明页，保持原样'), `${name}：没有认出封面`);
  }
}

// ── 中、英文摘要各自另起一页（spike/layout/make_abstract_fixture.py）：学位论文模板默认开，期刊、通用模板不开
{
  console.log('\n── 中、英文摘要各自另起一页');
  const topBlocks = (xml: string) => xml.slice(xml.indexOf('<w:body>')).match(/<w:p[ >][\s\S]*?<\/w:p>|<w:p\/>|<w:tbl>[\s\S]*?<\/w:tbl>/g) ?? [];
  const thesisPreset = LAYOUT_PRESETS.find((x) => x.id === 'cnThesis')!;
  const PBB = /<w:pageBreakBefore\/>/;
  check(LAYOUT_PRESETS.every((x) => x.abstractBreak === (x.group === '学位论文' ? 'page' : 'keep')), '学位论文模板默认中、英文摘要各自另起一页，其余不开');
  check(normalizeLayoutProfile({ ...thesisPreset, abstractBreak: undefined }).abstractBreak === 'page'
    && normalizeLayoutProfile({ ...LAYOUT_PRESETS[0], abstractBreak: undefined }).abstractBreak === 'keep',
  '老方案没有这一项：预设照预设，其余保持原稿');
  const exportOf = async (data: Uint8Array, p: LayoutProfile) =>
    topBlocks(await (await JSZip.loadAsync((await format(data, p, {})).docx)).file('word/document.xml')!.async('string'));
  const off = { ...thesisPreset, abstractBreak: 'keep' as const };
  // [样例, 要换页的那几块的起点, 导出时哪几段段前分页]。中文那一块前面只有题目、作者这种短行的（摘要就在首页）不分
  const cases: [string, string[], ((x: string) => boolean)[]][] = [
    // 「摘要」二字单独一行：「Abstract: ……」前面插了「Abstract」一行，换页挂在那一行上
    ['abstract-thesis.docx', ['Abstract:'], [(x) => visible(x).trim() === 'Abstract']],
    ['abstract-journal.docx', ['Research on'], [(x) => visible(x).startsWith('Research on')]],
    ['abstract-front.docx', ['摘要', 'ABSTRACT'], [(x) => visible(x).trim() === '摘要', (x) => visible(x).trim() === 'ABSTRACT']],
  ];
  for (const [name, starts, breaks] of cases) {
    const data = new Uint8Array(readFileSync(`${root}fixtures/${name}`));
    const ps = paras((await analyze(data)).blocks);
    const at = abstractStarts(ps, (p) => p.auto).map((id) => textOf(ps.find((p) => p.id === id)!));
    check(at.length === starts.length && at.every((t, k) => t.startsWith(starts[k])),
      `${name}：从「${starts.join('」「')}」换页（实际 ${at.map((t) => t.slice(0, 8)).join('、')}）`);
    const on = await exportOf(data, thesisPreset);
    const hits = on.filter((x) => PBB.test(x) && !/TOC|w:val="Heading1"|w:val="TWHeading1"/.test(x));
    check(breaks.every((f) => hits.some(f)) && hits.length === breaks.length,
      `${name}：开着时只在 ${breaks.length} 处段前分页（${hits.map((x) => visible(x).slice(0, 10)).join('、')}）`);
    const offHits = (await exportOf(data, off)).filter((x) => PBB.test(x) && breaks.some((f) => f(x)));
    check(!offHits.length, `${name}：关掉时不分页`);
  }
  // 穿插着写的（摘要 → Abstract → 关键词 → Key words）：英文那一块不分；前面有说明文字，中文那一块照分
  let id = 0;
  const P = (role: BlockRole, s: string): LayoutPara => ({ k: 'p', id: ++id, auto: role, why: '', runs: [{ k: 't', s }] } as LayoutPara);
  const mixed = [P('body', '本文得到某某基金资助。'), P('title', '题目'), P('abstract', '摘要：中文摘要的内容'),
    P('abstract', 'Abstract: English abstract here'), P('keywords', '关键词：甲；乙'), P('keywords', 'Key words: a; b'), P('h1', '1 引言')];
  const mx = abstractStarts(mixed, (p) => p.auto);
  check(mx.length === 1 && mx[0] === mixed[1].id, '中英文穿插着写的：英文那一块不分，中文那一块连题目一起换页');
  // 长英文题目（二三十个词、没有句号）不算正文：前面只有中英文题目、作者的，中文摘要不分
  const longTitle = [P('title', '题目'), P('body', `${'Scenario driven implementation '.repeat(8)}model`), P('abstract', '摘要：内容')];
  check(!abstractStarts(longTitle, (p) => p.auto).length, '前面只有题目、作者（含很长的英文题目）：中文摘要不分');
}

// ── 题目套了标题 1、章从标题 2 起（作者行夹在题目和摘要之间）：题目不进目录，章按编号上提一级
{
  console.log('\n── 题目占了标题 1');
  const zip = await JSZip.loadAsync(new Uint8Array(readFileSync(`${root}fixtures/messy-cn.docx`)));
  const src = await zip.file('word/document.xml')!.async('string');
  const t = (x: string) => `<w:r><w:t xml:space="preserve">${x}</w:t></w:r>`;
  const P = (style: string | null, x: string) =>
    `<w:p>${style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ''}${t(x)}</w:p>`;
  const blocks = [
    P('Heading1', '刚柔并济：场景驱动如何重构动态能力'),
    P(null, '彭本红 张超越'),
    P(null, '摘要：这是一段摘要，用来说明研究问题。后面还有一些话，把段落写长一点。'),
    P(null, '关键词：场景驱动、动态能力'),
    P('Heading2', '1. 引言'),
    P(null, '正文从这里开始，写得比较长，用来占住正文的位置，避免被当成标题。'),
    P('Heading3', '1.1 研究背景'),
    P('Heading4', '1.1.1 数据来源'),
    P('Heading2', '参考文献'),
    P(null, '[1] 张三. 某某研究[J]. 某某学报, 2020.'),
  ].join('');
  const start = src.indexOf('>', src.indexOf('<w:body')) + 1;
  zip.file('word/document.xml', src.slice(0, start) + blocks + src.slice(src.lastIndexOf('<w:sectPr')));
  const data = new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
  const ps = paras((await analyze(data)).blocks);
  const role = (s: string) => ps.find((p) => textOf(p).startsWith(s))?.auto;
  check(role('刚柔并济') === 'title' && role('彭本红') === 'author', `题目、作者（实际 ${role('刚柔并济')} / ${role('彭本红')}）`);
  check(role('1. 引言') === 'h1' && role('1.1 研究背景') === 'h2' && role('1.1.1') === 'h3' && role('参考文献') === 'h1',
    `章上提一级（实际 ${role('1. 引言')} / ${role('1.1 研究背景')} / ${role('1.1.1')} / ${role('参考文献')}）`);
}

// ── 案例中心封面：「封面」带大纲级别，填写项是主题方向 / 专业领域 / 适用课程，落款是案例中心和日期
{
  console.log('\n── 案例中心封面');
  const zip = await JSZip.loadAsync(new Uint8Array(readFileSync(`${root}fixtures/messy-cn.docx`)));
  const src = await zip.file('word/document.xml')!.async('string');
  const t = (x: string) => `<w:r><w:rPr><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr><w:t xml:space="preserve">${x}</w:t></w:r>`;
  const line = `<w:r><w:drawing><wp:anchor><wp:extent cx="3346450" cy="635"/>`
    + `<wp:positionH relativeFrom="column"><wp:posOffset>1378585</wp:posOffset></wp:positionH>`
    + `<wp:positionV relativeFrom="paragraph"><wp:posOffset>563245</wp:posOffset></wp:positionV>`
    + `<a:prstGeom prst="line"/></wp:anchor></w:drawing></w:r>`;
  const P = (x: string, outline?: number, rule = false) =>
    `<w:p>${outline === undefined ? '' : `<w:pPr><w:outlineLvl w:val="${outline}"/></w:pPr>`}${rule ? line : ''}${t(x)}</w:p>`;
  const body = [
    P('封面', 2),
    P('刚柔并济：场景驱动如何重构动态能力'),
    P('主题方向：人工智能+', undefined, true),
    P('专业领域/方向：工商管理'),
    P('适用课程：企业战略管理'),
    P('作者姓名：彭本红、张超越'),
    P('工作单位：南京信息工程大学商学院'),
    P('中国专业学位案例中心'),
    P('2026年11月10日'),
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>刚柔并济：场景驱动如何重构动态能力</w:t></w:r></w:p>`,
    `<w:p><w:r><w:t>摘要：这是一段摘要，用来说明研究问题。</w:t></w:r></w:p>`,
  ].join('');
  const start = src.indexOf('>', src.indexOf('<w:body')) + 1;
  zip.file('word/document.xml', src.slice(0, start) + body + src.slice(src.lastIndexOf('<w:sectPr')));
  const data = new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
  const ps = paras((await analyze(data)).blocks);
  const cover = ps.filter((p) => textOf(p) === '封面' || textOf(p).startsWith('主题方向') || textOf(p).startsWith('2026年'));
  check(cover.length === 3 && cover.every((p) => p.auto === 'keep' && p.cover && p.look),
    `案例封面按原稿保留（实际 ${cover.map((p) => p.auto).join('/')}）`);
  check(ps.find((p) => textOf(p).startsWith('2026年'))?.pageAfter === 1, '封面最后一段之后换页');
  const rule = ps.find((p) => textOf(p).startsWith('主题方向'))?.runs.find((r) => r.k === 'ph' && r.rule);
  check(rule?.k === 'ph' && rule.rule?.x === 109 && rule.rule.y === 44 && rule.rule.w === 264,
    `封面横线按位置保留（实际 ${rule && rule.k === 'ph' ? JSON.stringify(rule.rule) : '无'}）`);
  const paper = ps.filter((p) => textOf(p).startsWith('刚柔并济'));
  check(paper.length === 2 && paper[0].auto === 'keep' && paper[1].auto === 'title',
    `封面上的题目留在封面里，正文题目另认（实际 ${paper.map((p) => p.auto).join('/')}）`);
}

// ── 脚注：只改已有脚注的格式，不改文字、编号和引用
{
  console.log('\n── 脚注格式');
  const zip = await JSZip.loadAsync(new Uint8Array(readFileSync(`${root}fixtures/messy-cn.docx`)));
  const document = await zip.file('word/document.xml')!.async('string');
  const ref = '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="2"/></w:r>';
  zip.file('word/document.xml', document.replace('</w:p>', `${ref}</w:p>`));
  zip.file('word/footnotes.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    + '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
    + '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
    + '<w:footnote w:id="2"><w:p><w:pPr><w:spacing w:before="120" w:after="120"/><w:ind w:firstLine="240"/>'
    + '<w:jc w:val="both"/></w:pPr><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/>'
    + '<w:rFonts w:ascii="Arial" w:eastAsia="黑体"/><w:sz w:val="28"/></w:rPr><w:footnoteRef/></w:r>'
    + '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="黑体"/><w:sz w:val="28"/><w:b/></w:rPr>'
    + '<w:t>这是一条不能改文字的脚注。</w:t></w:r></w:p></w:footnote></w:footnotes>');
  const ct = await zip.file('[Content_Types].xml')!.async('string');
  zip.file('[Content_Types].xml', ct.replace('</Types>',
    '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>'));
  const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
  zip.file('word/_rels/document.xml.rels', rels.replace('</Relationships>',
    '<Relationship Id="rIdTWFootnotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"'
    + ' Target="footnotes.xml"/></Relationships>'));
  const data = new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));

  const analyzed = await analyze(data);
  check(analyzed.stats.footnotes === 1, `识别出 1 条脚注（实际 ${analyzed.stats.footnotes}）`);
  const sourceNote = analyzed.footnotes.find((n) => n.id === '2');
  check(!!sourceNote && sourceNote.blocks.some((b) => b.k === 'p' && textOf(b).includes('这是一条不能改文字的脚注')),
    '预览模型带回脚注正文');
  const withFootnote = normalizeLayoutProfile({
    ...LAYOUT_PRESETS[0],
    footnote: {
      ...LAYOUT_PRESETS[0].styles.body,
      sizePt: 8.5,
      cnFont: '楷体',
      enFont: 'Arial',
      bold: true,
      align: 'justify',
      lineMode: 'multiple',
      lineHeight: 1.25,
      spaceBeforePt: 0,
      spaceAfterPt: 0,
      firstLineIndentChars: 0,
      hangingChars: 0,
      leftIndentCm: 0,
    },
  });
  const out = await JSZip.loadAsync((await format(data, withFootnote, {})).docx);
  const notes = await out.file('word/footnotes.xml')!.async('string');
  const styles = await out.file('word/styles.xml')!.async('string');
  const fnStyle = /<w:style\b(?=[^>]*w:styleId="FootnoteText")[\s\S]*?<\/w:style>/.exec(styles)?.[0] ?? '';
  check(notes.includes('这是一条不能改文字的脚注。') && notes.includes('<w:footnoteRef/>'),
    '脚注文字、自动脚注号都还在');
  check(/<w:pStyle w:val="FootnoteText"\/>/.test(notes), '已有脚注段落接到 FootnoteText 样式');
  check(!/<w:(?:spacing|ind|jc)\b/.test(notes) && !/<w:(?:rFonts|sz|szCs)\b/.test(notes),
    '脚注里的直接段距、字体、字号已清掉，不再盖住方案设置');
  check(fnStyle.includes('<w:sz w:val="17"/>') && fnStyle.includes('w:eastAsia="楷体"')
    && fnStyle.includes('<w:b/>') && fnStyle.includes('w:line="300"'),
  'FootnoteText 写入 8.5pt / 楷体 / 加粗 / 1.25 倍行距');
  const doc = await out.file('word/document.xml')!.async('string');
  check(doc.includes('<w:footnoteReference w:id="2"/>') && wellFormed(notes) === null,
    '导出后引用仍指向原脚注，footnotes.xml 良构');
}

console.log(failed ? `\n❌ ${failed} 项未通过` : '\n✅ 全部通过');
process.exit(failed ? 1 : 0);
