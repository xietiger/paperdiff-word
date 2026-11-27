/**
 * Strict OOXML → 普通（Transitional）docx。
 *
 * IEEE 的官方 Word 会议模板（2026-10 下载的 conference-template-a4.docx）存的是 Strict 格式：
 * 命名空间是 purl.oclc.org，长度写成「54pt」「14.40pt」而不是 twip 整数，「左右」写成 start / end。
 * 照着模板写的论文另存后多半还是这个格式。不转的话，页边距、缩进、间距全读成 NaN，
 * 导出时又会把普通格式的样式、关系混进 Strict 文档。
 *
 * 读进来就整包转成普通格式，后面的解析、改写一行都不用改。普通 docx 不经过这里（一个字节都不动）。
 * 只转我们会读、会写的那些东西；转不了的（少见的 Strict 专有写法）原样留着，Word 照样认。
 */
import type { DocxPackage } from '@toword/crossref/pkg';
import { DOCUMENT } from '@toword/crossref/pkg';

const PURL = 'http://purl.oclc.org/ooxml/';
const OXML = 'http://schemas.openxmlformats.org/';

export function isStrict(pkg: DocxPackage): boolean {
  return pkg.read(DOCUMENT).includes(`${PURL}wordprocessingml/main`);
}

/** 一个 purl 命名空间 / 关系类型 → 普通格式的写法 */
function transitionalUri(path: string): string {
  // officeDocument/relationships/extendedProperties 这类关系类型
  const rel = /^officeDocument\/relationships(?:\/(.+))?$/.exec(path);
  if (rel) {
    const type = rel[1] === 'extendedProperties' ? 'extended-properties' : rel[1];
    return `${OXML}officeDocument/2006/relationships${type ? `/${type}` : ''}`;
  }
  const m = /^(wordprocessingml|drawingml|officeDocument|schemaLibrary|spreadsheetml|presentationml)\/(.+)$/.exec(path);
  if (!m) return PURL + path;
  const tail = m[1] === 'officeDocument' && m[2] === 'extendedProperties' ? 'extended-properties' : m[2];
  return `${OXML}${m[1]}/2006/${tail}`;
}

const PT: Record<string, number> = { pt: 1, in: 72, cm: 72 / 2.54, mm: 72 / 25.4, pc: 12, pi: 12 };
/** 这几个元素的 w:val 以半磅为单位（字号、字距调整、升降）；其余 w: 长度都是 twip */
const HALF_POINTS = new Set(['sz', 'szCs', 'kern', 'position']);

function measure(value: string, unit: string, el: string, attr: string, prefix: string): string {
  const pt = Number(value) * PT[unit];
  if (prefix !== 'w') return String(Math.round(pt * 12700)); // DrawingML：EMU
  return String(Math.round(HALF_POINTS.has(el) && attr === 'val' ? pt * 2 : pt * 20));
}

function convertXml(xml: string): string {
  let s = xml
    .replace(/http:\/\/purl\.oclc\.org\/ooxml\/([A-Za-z]+(?:\/[A-Za-z]+)*)/g, (_m, path: string) => transitionalUri(path))
    .replace(/\s(?:w:)?conformance="strict"/g, '');
  // 长度：54pt → 1080（twip）、<w:sz w:val="10pt"/> → 20（半磅）。按所在元素定单位
  s = s.replace(/<(\w+):(\w+)(\s[^>]*)>/g, (tag, ep: string, el: string, attrs: string) => {
    if (!/\d(?:pt|in|cm|mm|pc|pi)"/.test(attrs)) return tag;
    // 属性没写前缀的（DrawingML 的 cx、cy）跟元素的前缀走
    const out = attrs.replace(/(\s)(?:(\w+):)?(\w+)="(-?\d+(?:\.\d+)?)(pt|in|cm|mm|pc|pi)"/g,
      (_m, sp: string, ap: string | undefined, attr: string, v: string, unit: string) =>
        `${sp}${ap ? `${ap}:` : ''}${attr}="${measure(v, unit, el, attr, ap ?? ep)}"`);
    return `<${ep}:${el}${out}>`;
  });
  // 百分比宽度：50% → 2500（五十分之一个百分点）
  s = s.replace(/\bw:w="(\d+(?:\.\d+)?)%"/g, (_m, v: string) => `w:w="${Math.round(Number(v) * 50)}"`);
  // start / end → left / right（缩进、边框、单元格边距、对齐、制表位）。
  // 元素只改边框（带 w:sz）和单元格边距（带 w:type）里的：编号定义里的 <w:start w:val="1"/> 是「从几编起」，不能动
  s = s
    .replace(/<w:start\b(?=[^>]*\bw:(?:sz|type)=)/g, '<w:left')
    .replace(/<w:end\b(?=[^>]*\bw:(?:sz|type)=)/g, '<w:right')
    .replace(/\bw:start(Chars)?="/g, 'w:left$1="')
    .replace(/\bw:end(Chars)?="/g, 'w:right$1="')
    .replace(/(<w:(?:jc|tab)\b[^>]*\bw:val=")start"/g, '$1left"')
    .replace(/(<w:(?:jc|tab)\b[^>]*\bw:val=")end"/g, '$1right"');
  return s;
}

/** 整包转成普通格式：所有 XML 部件和关系表 */
export function strictToTransitional(pkg: DocxPackage): void {
  for (const name of pkg.order) {
    if (!/\.(?:xml|rels)$/i.test(name)) continue;
    const xml = pkg.read(name);
    if (!xml.includes(PURL) && !/conformance="strict"/.test(xml)) {
      // 没有 purl 命名空间的部件（docProps/core.xml 之类）里也不会有 Strict 的写法
      continue;
    }
    pkg.write(name, convertXml(xml));
  }
}
