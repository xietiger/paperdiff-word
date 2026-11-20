/**
 * docx 包的读写。
 *
 * 只动需要动的部件（document.xml / numbering.xml / settings.xml 以及两张登记表），
 * 其余部件 —— 图片、字体、页眉页脚、主题、样式 —— 原样搬过去。
 * 用户辛苦排的版全在那些部件里，碰都不该碰。
 */

import JSZip from 'jszip';
import { NUMBERING_SKELETON, abstractNumXml, numXml } from './build.ts';

const RELS_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export const DOCUMENT = 'word/document.xml';
export const NUMBERING = 'word/numbering.xml';
export const SETTINGS = 'word/settings.xml';
export const DOC_RELS = 'word/_rels/document.xml.rels';
export const CONTENT_TYPES = '[Content_Types].xml';

export class DocxPackage {
  /** 保持原始顺序，重新打包时不打乱 */
  readonly order: string[] = [];
  private files = new Map<string, Uint8Array>();
  private text = new Map<string, string>();

  static async load(data: Uint8Array | ArrayBuffer): Promise<DocxPackage> {
    let zip: JSZip;
    try {
      zip = await JSZip.loadAsync(data);
    } catch {
      throw new DocxError('这个文件不是有效的 .docx。如果是老的 .doc，请先用 Word 另存为 .docx');
    }
    const pkg = new DocxPackage();
    for (const name of Object.keys(zip.files)) {
      const entry = zip.files[name];
      if (entry.dir) continue;
      pkg.order.push(name);
      pkg.files.set(name, await entry.async('uint8array'));
    }
    if (!pkg.files.has(DOCUMENT)) {
      throw new DocxError('文件里没有 word/document.xml，不是 Word 文档');
    }
    return pkg;
  }

  has(name: string): boolean {
    return this.text.has(name) || this.files.has(name);
  }

  read(name: string): string {
    const cached = this.text.get(name);
    if (cached !== undefined) return cached;
    const raw = this.files.get(name);
    if (!raw) throw new DocxError(`文档缺少部件 ${name}`);
    const s = new TextDecoder('utf-8').decode(raw);
    this.text.set(name, s);
    return s;
  }

  /** 原始字节（图片等二进制部件用）。没有这个部件返回 undefined */
  bytes(name: string): Uint8Array | undefined {
    return this.files.get(name);
  }

  write(name: string, xml: string): void {
    if (!this.order.includes(name)) this.order.push(name);
    this.text.set(name, xml);
  }

  async pack(): Promise<Uint8Array> {
    const zip = new JSZip();
    for (const name of this.order) {
      const edited = this.text.get(name);
      zip.file(name, edited !== undefined ? edited : this.files.get(name)!);
    }
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  // ───────────────────────────────────────── 部件登记

  /**
   * 挂上参考文献用的编号定义，返回 numId。
   * 文档本来就有 numbering.xml 时并进去，并且要避开已用的 id ——
   * 撞了 id 会把用户原有的编号列表格式改掉。
   */
  ensureNumbering(): number {
    if (!this.has(NUMBERING)) {
      const id = 900;
      this.write(NUMBERING, NUMBERING_SKELETON(abstractNumXml(id) + numXml(id, id)));
      this.registerPart(
        NUMBERING, 'numbering.xml',
        `${RELS_NS}/numbering`,
        'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml',
      );
      return id;
    }

    const src = this.read(NUMBERING);
    const maxOf = (re: RegExp): number => {
      let max = 0;
      for (const m of src.matchAll(re)) max = Math.max(max, Number(m[1]));
      return max;
    };
    const abstractId = maxOf(/<w:abstractNum[^>]*w:abstractNumId="(\d+)"/g) + 1;
    const numId = maxOf(/<w:num[ >][^>]*w:numId="(\d+)"/g) + 1;

    // schema 要求所有 abstractNum 排在所有 num 之前
    const firstNum = src.search(/<w:num[ >]/);
    const cut = firstNum >= 0 ? firstNum : src.lastIndexOf('</w:numbering>');
    const merged = src.slice(0, cut) + abstractNumXml(abstractId) + src.slice(cut);
    this.write(NUMBERING, insertBefore(merged, '</w:numbering>', numXml(numId, abstractId)));

    // 已有 numbering.xml 的文档，登记表里一定也有了，但便宜起见再确认一次
    this.registerPart(
      NUMBERING, 'numbering.xml',
      `${RELS_NS}/numbering`,
      'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml',
    );
    return numId;
  }

  /**
   * 往 [Content_Types].xml 与 document.xml.rels 里补登记，已有就不动。
   * @toword/layout 补 styles.xml 时也用它，所以是公开的。
   */
  registerPart(part: string, target: string, type: string, contentType: string): void {
    const ct = this.read(CONTENT_TYPES);
    if (!ct.includes(`PartName="/${part}"`)) {
      this.write(CONTENT_TYPES, appendInside(
        ct, 'Types',
        `<Override PartName="/${part}" ContentType="${contentType}"/>`,
      ));
    }

    const rels = this.read(DOC_RELS);
    // 按目标或按类型认都算登记过：有的文档写的是绝对路径 Target="/word/styles.xml"，
    // 只比文件名会再登记一条重复的（styles、numbering 这类一篇只能有一个）
    if (!rels.includes(`Target="${target}"`) && !rels.includes(`Type="${type}"`)) {
      let max = 0;
      for (const m of rels.matchAll(/Id="rId(\d+)"/g)) max = Math.max(max, Number(m[1]));
      this.write(DOC_RELS, appendInside(
        rels, 'Relationships',
        `<Relationship Id="rId${max + 1}" Type="${type}" Target="${target}"/>`,
      ));
    }
  }

  /**
   * 让 Word 一打开文档就刷新所有域。
   *
   * 不加这个，用户拿到的是缓存值，得自己全选按 F9 —— 而绝大多数人根本不知道
   * 有 F9 这回事，只会觉得「编号没变，这工具没用」。
   */
  enableUpdateFields(): void {
    if (!this.has(SETTINGS)) {
      this.write(SETTINGS,
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n`
        + `<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">`
        + `<w:updateFields w:val="true"/></w:settings>`);
      this.registerPart(
        SETTINGS, 'settings.xml',
        `${RELS_NS}/settings`,
        'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml',
      );
      return;
    }
    const src = this.read(SETTINGS);
    if (src.includes('<w:updateFields')) return;
    // schema 里 updateFields 排在 compat 之前
    const anchor = src.includes('<w:compat') ? '<w:compat' : '</w:settings>';
    this.write(SETTINGS, insertBefore(src, anchor, '<w:updateFields w:val="true"/>'));
  }
}

function insertBefore(src: string, anchor: string, xml: string): string {
  const at = src.lastIndexOf(anchor);
  if (at < 0) throw new DocxError(`部件结构异常：找不到 ${anchor}`);
  return src.slice(0, at) + xml + src.slice(at);
}

/**
 * 往元素内部的末尾插入，**兼容自闭合写法**。
 *
 * 空的登记表常被写成 `<Relationships xmlns="…"/>` —— 没有闭合标签，
 * 直接找 `</Relationships>` 会找不到。@toword/render 生成的最小 docx 就是这样，
 * 真实用户里「没有任何外部关系的纯文字文档」也会是这样。
 */
function appendInside(src: string, tag: string, xml: string): string {
  const close = `</${tag}>`;
  const at = src.lastIndexOf(close);
  if (at >= 0) return src.slice(0, at) + xml + src.slice(at);

  const selfClosing = new RegExp(`<${tag}([^>]*?)\\s*/>`);
  const m = selfClosing.exec(src);
  if (m) return src.replace(m[0], `<${tag}${m[1]}>${xml}</${tag}>`);

  throw new DocxError(`部件结构异常：找不到 <${tag}> 元素`);
}

/** 用户可见的错误 —— 文案要能直接显示给用户，不能是英文堆栈 */
export class DocxError extends Error {
  readonly userFacing = true;
}

/** 文档里已用过的最大书签 id，新书签从它之后开始，避免撞号 */
export function nextBookmarkId(xml: string): number {
  let max = 0;
  for (const m of xml.matchAll(/<w:bookmark(?:Start|End)[^>]*w:id="(\d+)"/g)) {
    max = Math.max(max, Number(m[1]));
  }
  return max + 1;
}
