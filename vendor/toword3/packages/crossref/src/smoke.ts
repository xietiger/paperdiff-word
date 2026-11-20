/**
 * 冒烟测试：拿 spike 那份埋满脏数据的样例论文，两种方案各跑一遍。
 *
 * 断言的是**结果语义**而不是字节：正文标号有没有被正确识别、域有没有指对书签、
 * 上标有没有掉格式、区间在两种方案下的渲染差异对不对。
 *
 *   npm run smoke -w @toword/crossref
 */

import { readFile, mkdir, writeFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';
import type { CrossrefMode } from '@toword/shared/crossref';
import { analyze, convert, mentions, restyleCitations } from './index.ts';
import type { CiteWork } from '@toword/shared/citeform';

const FIXTURE = fileURLToPath(
  new URL('../../../spike/crossref/fixtures/sample-paper.docx', import.meta.url));
const OUT_DIR = fileURLToPath(new URL('../../../spike/crossref/out/', import.meta.url));

let failed = 0;

function check(ok: boolean, label: string, detail = ''): void {
  console.log(`  ${ok ? '✓' : '✗'} ${label}${detail && !ok ? `  ← ${detail}` : ''}`);
  if (!ok) failed++;
}

/** 把域展开成可读形式：«REF 书签» 后面跟缓存值 */
function readable(xml: string): string {
  return xml
    .replace(/<w:instrText[^>]*>([^<]*)<\/w:instrText>/g, (_, code) => `«${code.trim()}»`)
    .replace(/<[^>]+>/g, '');
}

async function documentXml(docx: Uint8Array): Promise<string> {
  const zip = await JSZip.loadAsync(docx);
  return zip.file('word/document.xml')!.async('string');
}

async function run(): Promise<void> {
  const data = new Uint8Array(await readFile(FIXTURE));

  console.log('\n分析（两种方案共用同一次解析）');
  const { reports } = await analyze(data);
  const r = reports.renumber;
  check(r.entries.length === 9, `文献列表识别出 9 条`, `实际 ${r.entries.length}`);
  check(r.fields === 8, `生成 8 个域`, `实际 ${r.fields}`);
  check(r.entries[2].text.startsWith('王强'), '全角［3］+ 无空格的条目解析正确', r.entries[2].text);
  check(r.entries[3].text.startsWith('刘洋'), 'Tab 分隔的条目解析正确', r.entries[3].text);
  check(r.entries[4].text.startsWith('Vaswani'), '前置全角空格的条目解析正确', r.entries[4].text);
  check(r.entries[8].cited === 0, '第 9 条被标记为「从未被引用」');
  check(r.citations.some((c) => c.token === '[12]' && c.status === 'out-of-range'),
    '[12] 被判为越界引用');
  check(r.citations.some((c) => c.token === '[0,1]' && c.status === 'skipped'),
    '[0,1] 被判为非引用');
  check(!r.citations.some((c) => c.token.includes('CLS')), '[CLS] 根本没被匹配');
  check(r.problems.some((p) => p.code === 'citation-out-of-range' && p.level === 'error'),
    '越界引用报为 error');
  const fb = r.fieldsByBracket;
  check(fb?.keep === 8 && fb.standard === 8 && fb.separate === 9,
    '体检报告按标号写法分别算出域数（保持 8 / 标准 8 / 逐个 9）', JSON.stringify(fb));

  for (const mode of ['renumber', 'label'] as CrossrefMode[]) {
    console.log(`\n${mode === 'renumber' ? '自动重排' : '保留标签'}方案`);
    const { docx } = await convert(data, mode);
    const xml = await documentXml(docx);
    const text = readable(xml);

    check(xml.includes('<w:bookmarkStart'), '文献列表已加书签');
    check((xml.match(/<w:instrText/g) ?? []).length === 8, '正文生成了 8 个 REF 域');
    check(xml.includes('mc:Ignorable'), '原文档的命名空间声明没丢');
    check(text.includes('[CLS] 标记'), '[CLS] 原样保留');
    check(text.includes('效果[12]'), '越界的 [12] 原样保留');

    const zip = await JSZip.loadAsync(docx);
    check(zip.file('word/settings.xml') !== null
      && (await zip.file('word/settings.xml')!.async('string')).includes('updateFields'),
      'settings.xml 已开启打开即刷新');

    // 上标那处 [7]：域的 5 个 run 必须都带 superscript
    const sup = /(<w:r>(?:(?!<\/w:r>).)*?_Ref700000007(?:(?!<\/w:r>).)*?<\/w:r>)/.exec(xml);
    const around = sup ? xml.slice(Math.max(0, sup.index - 400), sup.index + 900) : '';
    const supRuns = (around.match(/vertAlign w:val="superscript"/g) ?? []).length;
    check(supRuns >= 5, '上标引用的域继承了 superscript', `只有 ${supRuns} 个 run 带上标`);

    if (mode === 'renumber') {
      check((await zip.file('word/numbering.xml')?.async('string') ?? '').includes('[%1]'),
        'numbering.xml 的编号格式是 [%1]');
      check(xml.includes('<w:numPr>'), '文献段落挂上了自动编号');
      check(xml.includes('\\r'), '域代码带 \\r（取段落编号）');
      check(text.includes('挑战«REF _Ref700000004 \\r \\h \\* MERGEFORMAT»[4]-«REF _Ref700000006 \\r \\h \\* MERGEFORMAT»[6]。'),
        '区间渲染成 [4]-[6]', text.slice(text.indexOf('挑战'), text.indexOf('挑战') + 90));
      check(!/参考文献[\s\S]{0,40}\[1\] 张伟/.test(text), '文献列表的手打「[1] 」前缀已删除');

      // compact（标准格式）：文献表改用 SEQ 编号，正文 REF 取书签文字（纯数字），方括号是普通文字
      const cx = await convert(data, mode, { compact: true });
      const compact = readable(await documentXml(cx.docx));
      check(compact.includes('挑战[«REF _Ref700000004 \\h \\* MERGEFORMAT»4-«REF _Ref700000006 \\h \\* MERGEFORMAT»6]。'),
        'compact：区间渲染成 [4-6]', compact.slice(compact.indexOf('挑战'), compact.indexOf('挑战') + 90));
      check(!compact.includes('\\t') && !compact.includes('\\r'), 'compact：不用 \\t（WPS 不认）也不用 \\r');
      check((compact.match(/\[«SEQ TWRef \\\* ARABIC»\d+\]/g) ?? []).length === 9, 'compact：9 条文献开头都是 [SEQ]');
      check(cx.report.numbering === 'seq', 'compact：报告标明是 SEQ 编号（要按两次 F9）');
      check(!(await documentXml(cx.docx)).includes('<w:numPr><w:ilvl'), 'compact：文献表不挂列表编号');
    } else {
      check((zip.file('word/numbering.xml')) === null, '标签方案不碰 numbering.xml');
      check(!xml.includes('\\r'), '域代码不带 \\r（取书签文字）');
      check(text.includes('挑战[«REF _Ref700000004 \\h \\* MERGEFORMAT»4-«REF _Ref700000006 \\h \\* MERGEFORMAT»6]'),
        '区间渲染成 [4-6]', text.slice(text.indexOf('挑战'), text.indexOf('挑战') + 90));
      check(text.includes('[1] 张伟') || text.includes('1] 张伟'), '文献列表的手打编号原样保留');
    }

    await mkdir(OUT_DIR, { recursive: true });
    const out = `${OUT_DIR}ts-${mode}.docx`;
    await writeFile(out, docx);
    console.log(`  → ${out}`);
  }

  await listFormatChecks(data);
  await superscriptChecks(data);
  await authorYearChecks(data);
  await colorChecks(data);
  await bracketChecks(data);
  await mentionChecks();

  console.log(failed === 0 ? '\n✅ 全部通过\n' : `\n❌ ${failed} 项未通过\n`);
  process.exit(failed === 0 ? 0 : 1);
}

/**
 * 文献条目套着正文格式（两端对齐 + 首行缩进）的常见文档：两种方案都要排成左对齐 + 悬挂缩进；
 * 样例里本来就是悬挂缩进的条目一个字节都不动（上面两种方案已经跑过原样例）。
 */
async function listFormatChecks(input: Uint8Array): Promise<void> {
  console.log('\n── 文献列表套着正文格式');
  const zip = await JSZip.loadAsync(input);
  const src = await zip.file('word/document.xml')!.async('string');
  const hanging = '<w:pPr><w:ind w:left="480" w:hanging="480"/></w:pPr>';
  check(src.includes(hanging), '样例的条目本来是悬挂缩进');
  zip.file('word/document.xml', src.replaceAll(hanging, '<w:pPr><w:jc w:val="both"/><w:ind w:firstLine="480"/></w:pPr>'));
  const messy = new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
  for (const mode of ['renumber', 'label'] as CrossrefMode[]) {
    const { docx, report } = await convert(messy, mode);
    const xml = await documentXml(docx);
    const list = xml.slice(xml.indexOf('>参考文献<')); // 标题那一段；第 9 条正文里也有「参考文献」四个字
    const paras = [...list.matchAll(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g)].map((m) => m[0]).filter((q) => q.includes('<w:bookmarkStart'));
    const good = paras.filter((q) => q.includes('<w:ind w:left="480" w:hanging="480"/><w:jc w:val="left"/>')
      && !q.includes('w:firstLine') && !q.includes('w:val="both"'));
    check(paras.length >= 8 && good.length === paras.length,
      `${mode}：${paras.length} 条文献都改成左对齐 + 悬挂缩进`, `合格 ${good.length} / ${paras.length}`);
    check(report.fields === 8, `${mode}：交叉引用域照常生成`, `实际 ${report.fields}`);
  }
}

/** 引用标号标蓝：域的 5 个 run 全带颜色（按 F9 更新后不掉）；作者-年份的链接也带；默认不带 */
async function colorChecks(input: Uint8Array): Promise<void> {
  console.log('\n── 引用标号蓝色');
  const blue = '<w:color w:val="0000FF"/>';
  const plainXml = await documentXml((await convert(input, 'renumber')).docx);
  check(!plainXml.includes(blue), '默认不上色');
  const xml = await documentXml((await convert(input, 'renumber', { colored: true })).docx);
  const body = xml.slice(0, xml.indexOf('>参考文献<'));
  const fieldRuns = [...body.matchAll(/<w:r>(?:(?!<\/w:r>)[\s\S])*?<w:(fldChar|instrText)\b[\s\S]*?<\/w:r>/g)].map((m) => m[0]);
  check(fieldRuns.length >= 32 && fieldRuns.every((r) => r.includes(blue)),
    `自动重排：域的每个 run 都是蓝色（${fieldRuns.length} 个）`, `蓝色 ${fieldRuns.filter((r) => r.includes(blue)).length}`);
  check(fieldRuns.every((r) => r.includes('superscript')), '上标与蓝色可以同时有');
  const labels = Array.from({ length: 9 }, (_, i) => `作者${i + 1}, ${2000 + i + 1}`);
  const ay = await documentXml((await convert(input, 'authorYear', {
    colored: true, authorYear: { labels, order: labels.map((_, i) => i) },
  })).docx);
  const linkRuns = [...ay.matchAll(/<w:hyperlink [^>]*>([\s\S]*?)<\/w:hyperlink>/g)].map((m) => m[1]);
  check(linkRuns.length > 0 && linkRuns.every((r) => r.includes(blue)), '作者-年份：标注链接是蓝色');
}

/** 作者-年份制：正文 [n] 换成 (标注) 超链接、挨着的合成一处；文献表去序号、按给定顺序重排 */
async function authorYearChecks(input: Uint8Array): Promise<void> {
  console.log('\n── 作者-年份制');
  const { scanTags } = await import('./xml.ts');
  const labels = Array.from({ length: 9 }, (_, i) => `作者${i + 1}, ${2000 + i + 1}`);
  const order = [8, 7, 6, 5, 4, 3, 2, 1, 0]; // 倒过来排，好认
  let threw = false;
  try { await convert(input, 'authorYear'); } catch { threw = true; }
  check(threw, '没给标注时拒绝生成');

  const { docx, report } = await convert(input, 'authorYear', { authorYear: { labels, order } });
  const xml = await documentXml(docx);
  const text = readable(xml);
  const stack: string[] = [];
  let bad = '';
  for (const t of scanTags(xml)) {
    if (t.selfClosing) continue;
    if (t.closing) { if (stack.pop() !== t.name) { bad = t.name; break; } } else stack.push(t.name);
  }
  check(!bad && !stack.length, 'XML 良构', bad || stack.slice(-3).join('>'));
  check(!xml.includes('fldChar'), '没有域（作者-年份不需要重排）');
  check(report.superscript === false, '作者-年份制不上标');
  const links = (xml.match(/<w:hyperlink w:anchor="_Ref7/g) ?? []).length;
  check(links === report.fields && links > 0, `正文标注都是指向文献书签的超链接（${links} 个）`);
  const heading = text.indexOf('参考文献');
  const body = text.slice(0, heading);
  check(!/\[[1-9]\]/.test(body.replace('[12]', '')), '正文里的 [n] 都换掉了（越界的 [12] 原样保留）', body.match(/\[[0-9,\-–]+\]/g)?.join(' '));
  check(/\(作者4, 2004; 作者5, 2005; 作者6, 2006\)/.test(body), '区间 [4-6] 展开成三个标注', body.slice(body.indexOf('挑战'), body.indexOf('挑战') + 60));
  const list = text.slice(heading);
  const pos = [9, 1].map((n) => list.indexOf(['', '张伟', 'Devlin', '王强', '刘洋', 'Vaswani', '赵敏', 'Liu Y', '孙浩', '国家标准化'][n]));
  check(pos[0] > 0 && pos[1] > pos[0], '文献表按给定顺序重排（第 9 条排到最前）');
  check(!/\[\d+\]\s*(张伟|Devlin)/.test(list) && !xml.slice(xml.indexOf('>参考文献<')).includes('w:numId w:val="900"'),
    '文献表去掉了序号');
  await writeFile(`${OUT_DIR}ts-authorYear.docx`, docx);
}

/** 中文论文：正文标号整个排成上标；显式关掉时保持原格式（样例里只有 [7] 本来就是上标） */
async function superscriptChecks(input: Uint8Array): Promise<void> {
  console.log('\n── 正文标号上标');
  const { reports } = await analyze(input);
  check(reports.renumber.superscript && reports.label.superscript, '中文样例：报告里标明会排成上标');
  const fieldResults = (xml: string) => {
    const body = xml.slice(0, xml.indexOf('>参考文献<'));
    // 域结果那个 run：紧跟在 separate 之后、带着文字的 run
    return [...body.matchAll(/<w:fldChar w:fldCharType="separate"\/><\/w:r><w:r>([\s\S]*?)<\/w:r>/g)].map((m) => m[1]);
  };
  for (const mode of ['renumber', 'label'] as CrossrefMode[]) {
    const auto = fieldResults(await documentXml((await convert(input, mode)).docx));
    const sup = auto.filter((r) => r.includes('<w:vertAlign w:val="superscript"/>')).length;
    check(auto.length === 8 && sup === 8, `${mode}：8 个交叉引用都是上标`, `上标 ${sup} / ${auto.length}`);
    const off = fieldResults(await documentXml((await convert(input, mode, { superscript: false })).docx));
    const kept = off.filter((r) => r.includes('superscript')).length;
    check(kept === 1, `${mode}：关掉上标时只有原本就是上标的那处保持上标`, `实际 ${kept}`);
  }
}

await run();

/**
 * 根据作者补引用标号（mentions.ts）：样例里的作者、年份直接写好（服务端是 AI / 规则拆的），
 * 测识别哪些该补、哪些不该补，以及补上后照常转成交叉引用
 */
async function mentionChecks(): Promise<void> {
  console.log('\n── 根据作者补引用标号');
  const data = new Uint8Array(await readFile(fileURLToPath(
    new URL('../../../spike/crossref/fixtures/mentions-paper.docx', import.meta.url))));
  const W = (year: number, ...names: string[]): CiteWork => ({
    year, title: '', authors: names.map((n) => (/[一-鿿]/.test(n) ? { family: '', given: null, literal: n } : { family: n, given: null })),
  });
  const works = [W(2021, '张伟', '李强'), W(2019, 'Smith', 'Lee'), W(2020, '王强'), W(2018, '刘洋', '赵敏'),
    W(2022, '陈明'), W(2022, '陈明'), W(2019, 'Lee')];
  const items = await mentions(data, works);
  const show = items.map((m) => `${m.mention}→${m.candidates.map((c) => c.index).join('/')}`);
  const find = (s: string) => items.filter((m) => m.mention.startsWith(s));
  check(find('张伟（2021）')[0]?.chosen === 1, '叙述式「张伟（2021）」→ 第 1 条', show.join(' | '));
  check(find('Smith et al. (2019)')[0]?.chosen === 2, '「Smith et al. (2019)」→ 第 2 条（不会认成 Lee 2019）', show.join(' | '));
  const paren = items.filter((m) => m.before.includes('已有研究'));
  check(paren.length === 2 && paren.map((m) => m.chosen).join() === '3,2', '括号里两篇（王强，2020；Smith, 2019）各认一条', show.join(' | '));
  check(!find('刘洋').length, '「刘洋等（2018）[4]」后面已经有标号：不补');
  const chen = find('陈明（2022）')[0];
  check(!!chen && chen.chosen === null && chen.candidates.map((c) => c.index).join() === '5,6', '陈明 2022 有两篇：列出候选、不默认选', show.join(' | '));
  check(!items.some((m) => m.mention.includes('Ashlee')), '「Ashlee (2019)」不会认成 Lee');
  check(items.length === 5, '一共找到 5 处', show.join(' | '));

  const chosen: Record<string, number> = {};
  for (const m of items) chosen[m.id] = m.chosen ?? m.candidates[1].index;
  const out = await convert(data, 'renumber', { mentions: { works, chosen } });
  const text = readable(await documentXml(out.docx));
  check(out.report.mentionsAdded === 5, '补了 5 处（括号里两篇写在一起，也算两处）', `实际 ${out.report.mentionsAdded}`);
  check(/张伟（2021）«REF _Ref700000001 /.test(text), '「张伟（2021）」后面补上了指向第 1 条的交叉引用', text.slice(text.indexOf('张伟'), text.indexOf('张伟') + 60));
  check(/2019）«REF _Ref700000002 [^»]*»\[2\],?«REF _Ref700000003 /.test(text) || /2019）«REF _Ref700000002 [^»]*»\[2\][^«]{0,2}«REF _Ref700000003 /.test(text),
    '括号式合成一处 [2,3]', text.slice(text.indexOf('已有研究'), text.indexOf('已有研究') + 120));
  check(/陈明（2022）«REF _Ref700000006 /.test(text), '有歧义的按用户选的（第 6 条）');
  check(out.report.fields === 7, '域数 = 补的 5 个编号（[1] [2] [2,3] [6]）+ 原有的 [4]、[1]', `实际 ${out.report.fields}`);
  const none = await convert(data, 'renumber', { mentions: { works, chosen: { 0: 7 } } });
  check(none.report.mentionsAdded === 0, '选了不在候选里的文献：不补（不给前端往正文里乱塞标号的口子）');
  const ay = await convert(data, 'label', { mentions: { works, chosen } });
  check(ay.report.mentionsAdded === 5, '保留标签方案也能补');
  await writeFile(`${OUT_DIR}ts-mentions.docx`, out.docx);
}

/**
 * 标号写法：转换时的 bracket 选项（交叉引用 / 文献综述），以及只改文字的 restyleCitations（一键排版）。
 * 样例正文里有 [2,3]、[4-6]、上标的 [7]，还有越界的 [12] 和不是引用的 [0,1]。
 */
async function bracketChecks(input: Uint8Array): Promise<void> {
  console.log('\n── 标号写法');
  const sep = readable(await documentXml((await convert(input, 'renumber', { bracket: 'separate' })).docx));
  check(sep.includes('«REF _Ref700000002 \\r \\h \\* MERGEFORMAT»[2]«REF _Ref700000003 \\r \\h \\* MERGEFORMAT»[3]'),
    '逐个标注：[2,3] 拆成 [2][3]', sep.slice(sep.indexOf('趋势'), sep.indexOf('趋势') + 80));
  check(/«REF _Ref700000004 \\r \\h \\\* MERGEFORMAT»\[4\]«REF _Ref700000005 \\r \\h \\\* MERGEFORMAT»\[5\]«REF _Ref700000006 \\r \\h \\\* MERGEFORMAT»\[6\]/.test(sep),
    '逐个标注：[4-6] 展开成 [4][5][6]');
  const std = await convert(input, 'renumber', { bracket: 'standard' });
  const stdText = readable(await documentXml(std.docx));
  check(stdText.includes('[«REF _Ref700000002 \\h \\* MERGEFORMAT»2,«REF _Ref700000003 \\h \\* MERGEFORMAT»3]'),
    '标准格式：[2,3] 保持一对方括号，域取书签里的纯数字', stdText.slice(stdText.indexOf('趋势'), stdText.indexOf('趋势') + 90));
  check(stdText.includes('[«REF _Ref700000004 \\h \\* MERGEFORMAT»4-«REF _Ref700000006 \\h \\* MERGEFORMAT»6]'), '标准格式：[4-6] 区间两头各一个域');
  check(std.report.numbering === 'seq' && stdText.includes('«SEQ TWRef'), '标准格式：文献表用 SEQ 编号');
  const sepR = await convert(input, 'renumber', { bracket: 'separate' });
  check(sepR.report.numbering === 'list', '逐个标注：文献表仍是 Word 列表编号');
  check(stdText.includes('效果[12]') && stdText.includes('[0,1]'), '越界的 [12]、非引用的 [0,1] 原样不动');
  const refs = (stdText.match(/«REF /g) ?? []).length;
  check(std.report.fields === refs, '报告里的域数与文件里实际的域一致', `报告 ${std.report.fields}，实际 ${refs}`);
  // 所有 REF 域都带 \* MERGEFORMAT：不带 \r 的 REF 取书签文字，没有它 WPS 更新后会搬来文献表里的正文格式、上标掉回基线
  const refCodes = [...stdText.matchAll(/«(REF [^»]*)»/g)].map((m) => m[1]);
  check(refCodes.length > 0 && refCodes.every((c) => c.includes('\\* MERGEFORMAT')), '每个 REF 域都带 \\* MERGEFORMAT（更新后不掉上标）');
  const sepN = (await convert(input, 'renumber', { bracket: 'separate' })).report.fields;
  check(sepN === 9, '逐个标注：[4-6] 展开后多出一个域（8 → 9）', `实际 ${sepN}`);

  const src = await documentXml(input);
  const text = (x: string) => x.replace(/<w:instrText[^>]*>[^<]*<\/w:instrText>/g, '').replace(/<[^>]+>/g, '');
  const a = restyleCitations(src, { bracket: 'separate', superscript: 'keep' });
  check(text(a.xml).includes('[2][3]') && text(a.xml).includes('[4][5][6]'), '只改文字：逐个标注', `改了 ${a.changed} 处`);
  const b = restyleCitations(src, { bracket: 'standard', superscript: 'on' });
  check(text(b.xml).includes('[2,3]') && text(b.xml).includes('[4-6]'), '只改文字：标准格式');
  check((b.xml.match(/w:vertAlign w:val="superscript"/g) ?? []).length
    >= (src.match(/w:vertAlign w:val="superscript"/g) ?? []).length + 3, '只改文字：上标加上了');
  check(text(b.xml).includes('效果[12]') && text(b.xml).includes('[0,1]'), '只改文字：[12]、[0,1] 原样不动');
  const c = restyleCitations(src, { bracket: 'keep', superscript: 'off' });
  const seven = /<w:r>(?:(?!<\/w:r>).)*?<w:t[^>]*>\[7\]<\/w:t><\/w:r>/.exec(c.xml)?.[0] ?? '';
  check(seven !== '' && !seven.includes('superscript'), '只改文字：取消上标后 [7] 回到基线', seven.slice(0, 160));
  check(restyleCitations(src, { bracket: 'keep', superscript: 'keep' }).xml === src, '两项都「保持原文」时一个字节不动');

  // 交叉引用工具出来的稿子：标号全在 REF 域里，上标 / 取消上标也得改到（2026-10-20 用户反馈选了平排导出仍是上标）
  const fld = await documentXml((await convert(input, 'renumber', { bracket: 'separate' })).docx);
  const resultRun = (x: string, n: number) =>
    new RegExp(`fldCharType="separate"/></w:r><w:r>((?:(?!</w:r>).)*?)<w:t[^>]*>\\[${n}\\]</w:t>`).exec(x)?.[1] ?? null;
  const fOn = restyleCitations(fld, { bracket: 'keep', superscript: 'on' }).xml;
  check(resultRun(fOn, 2)?.includes('superscript') === true, '域里的标号：加上标', resultRun(fOn, 2) ?? '没找到 [2]');
  const fOff = restyleCitations(fOn, { bracket: 'keep', superscript: 'off', mark: 'magenta' }).xml;
  check(resultRun(fOff, 2) !== null && !resultRun(fOff, 2)!.includes('superscript') && resultRun(fOff, 2)!.includes('EC008C'),
    '域里的标号：取消上标（同时标品红）', resultRun(fOff, 2) ?? '没找到 [2]');
  check(text(fOff) === text(fld), '域里的标号：一个字都不改');
}
