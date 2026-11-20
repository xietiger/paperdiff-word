/**
 * 字体表（word/fontTable.xml）：方案里的西文字体登记上「是衬线还是无衬线」和替身。
 *
 * 期刊模板常用 Palatino Linotype、Book Antiqua 这类 Windows 字体，Mac 上没装。
 * 字体表里查不到它的时候，WPS 不知道这是个衬线体，退回系统默认的黑体类字体（2026-10 MDPI 英文稿整篇变成无衬线）。
 * 写上 family / panose，再给个 Mac 自带的替身（altName），Word、WPS 都会挑衬线体顶上。
 * 字体表里已有的条目只补 altName，别的不动；包里没有字体表的不新建。
 */
import type { DocxPackage } from '@toword/crossref/pkg';
import { encodeAttr } from './xmlutil.ts';

const FONT_TABLE = 'word/fontTable.xml';

interface FontMeta { panose: string; family: 'roman' | 'swiss'; alt?: string }

const META: Record<string, FontMeta> = {
  'Palatino Linotype': { panose: '02040502050505030304', family: 'roman', alt: 'Palatino' },
  'Book Antiqua': { panose: '02040602050305030304', family: 'roman', alt: 'Palatino' },
  Garamond: { panose: '02020404030301010803', family: 'roman' },
  Cambria: { panose: '02040503050406030204', family: 'roman' },
  Georgia: { panose: '02040502050405020303', family: 'roman' },
  'Times New Roman': { panose: '02020603050405020304', family: 'roman' },
  Calibri: { panose: '020F0502020204030204', family: 'swiss' },
  Arial: { panose: '020B0604020202020204', family: 'swiss' },
  Verdana: { panose: '020B0604030504040204', family: 'swiss' },
  Tahoma: { panose: '020B0604030504040204', family: 'swiss' },
};

export function declareFonts(pkg: DocxPackage, names: Iterable<string>): void {
  if (!pkg.has(FONT_TABLE)) return;
  let xml = pkg.read(FONT_TABLE);
  const before = xml;
  for (const name of new Set(names)) {
    const m = META[name];
    if (!m) continue;
    const esc = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const re = new RegExp(`<w:font\\s+w:name="${esc}"\\s*(?:/>|>([\\s\\S]*?)</w:font>)`);
    const hit = re.exec(xml);
    const alt = m.alt ? `<w:altName w:val="${encodeAttr(m.alt)}"/>` : '';
    if (!hit) {
      const entry = `<w:font w:name="${encodeAttr(name)}">${alt}<w:panose1 w:val="${m.panose}"/>`
        + `<w:charset w:val="00"/><w:family w:val="${m.family}"/><w:pitch w:val="variable"/></w:font>`;
      xml = xml.replace(/<\/w:fonts>\s*$/, `${entry}</w:fonts>`);
    } else if (alt && !/<w:altName\b/.test(hit[1] ?? '')) {
      const fixed = hit[1] === undefined
        ? `<w:font w:name="${encodeAttr(name)}">${alt}</w:font>`
        : hit[0].replace(/^<w:font[^>]*>/, (t) => t + alt);
      xml = xml.slice(0, hit.index) + fixed + xml.slice(hit.index + hit[0].length);
    }
  }
  if (xml !== before) pkg.write(FONT_TABLE, xml);
}
