/**
 * 浏览器里的「A4 分页」：把一串块级元素（段落、表格）排到一张张固定高度的纸上。
 *
 * 格式转换（web/md）与一键排版（web/fmt）的预览共用。只在浏览器里跑，依赖 DOM ——
 * 所以不从 index.ts 导出，走 `@toword/shared/paginate` 子路径，服务端永远不会碰到它。
 *
 * 做法与 Word 的思路一致，只是粗一些：
 *   - 段落放不下时按「行」劈开：前半段留在本页，后半段带到下一页（续行不再首行缩进）
 *   - 表格放不下时按「行」劈开，后半截是一张新表
 *   - 标题、表题这类「要跟下一段走」的元素不许孤零零落在页底
 *   - 一整页都放不下的东西（超大图片、超长代码块）让那一页撑高，不硬切
 *
 * 这是近似：浏览器与 Word 的字体度量、行高算法不同，分页点可能差一两行。成品以 Word 为准。
 */

export interface PaginateOptions {
  pageWidthPx: number;
  pageHeightPx: number;
  /** 页边距，px，顺序 上 / 右 / 下 / 左 */
  margin: [number, number, number, number];
  /** 页与页之间的缝，px */
  gap: number;
  /** 每张纸的 class（样式由调用方给：白底、阴影） */
  pageClass: string;
  /** el 要跟紧随其后的 next 在同一页（标题、表题、图片）。next 可能为 null */
  keepWithNext?: (el: HTMLElement, next: HTMLElement | null) => boolean;
  /** 一个段落被劈成两半之后调用：让调用方处理两半各自的标记（比如只在前半段显示标签） */
  onSplit?: (first: HTMLElement, rest: HTMLElement) => void;
  /** el 要从新的一页开始（Word 的「段前分页」）。本页还没有看得见的内容时不另起 */
  breakBefore?: (el: HTMLElement) => boolean;
  /**
   * 以 first 开头的那一页用别的纸张、页边距（一键排版：封面照原稿的页边距排）。返回 null 用默认的。
   * 换页时调用；first 是要放到新一页上的第一块（排完了是 null）
   */
  pageOf?: (first: HTMLElement | null) => { widthPx: number; heightPx: number; margin: [number, number, number, number] } | null;
  /**
   * 放不下时直接藏起来、不另起一页的元素（一键排版：封面页底的空行 —— 作者在 Word 里看着封面是一页，
   * 预览量出来多出一两行是估算误差，不该为几个空行多出一张白纸）
   */
  dropIfOverflow?: (el: HTMLElement) => boolean;
}

/**
 * 把 source 的子元素搬进 target，按页分好。source 会被搬空。
 * @returns 页数
 */
export function paginate(source: HTMLElement, target: HTMLElement, o: PaginateOptions): number {
  const doc = target.ownerDocument;
  let contentH = o.pageHeightPx - o.margin[0] - o.margin[2];
  target.replaceChildren();
  const queue = [...source.children] as HTMLElement[];

  let body!: HTMLElement;
  let pages = 0;
  const newPage = (first: HTMLElement | null = queue[0] ?? null) => {
    const g = o.pageOf?.(first) ?? { widthPx: o.pageWidthPx, heightPx: o.pageHeightPx, margin: o.margin };
    contentH = g.heightPx - g.margin[0] - g.margin[2];
    const pg = doc.createElement('div');
    pg.className = o.pageClass;
    pg.style.cssText = `box-sizing:border-box;width:${g.widthPx}px;min-height:${g.heightPx}px;`
      + `padding:${g.margin.map((m) => `${m}px`).join(' ')};`
      // 缝写成变量：外层整体缩放时调用方把 --tw-gap 设成 gap / 缩放比，屏幕上看到的就还是 gap
      + `margin:0 auto var(--tw-gap, ${o.gap}px);`;
    body = doc.createElement('div');
    // flow-root：页内第一段的段前距不许「穿」出纸面（外边距合并）
    body.style.cssText = 'display:flow-root;position:relative;';
    pg.append(body);
    target.append(pg);
    pages++;
  };
  const top = () => body.getBoundingClientRect().top;
  const bottomOf = (el: Element) => el.getBoundingClientRect().bottom - top();
  const fits = (el: Element) => bottomOf(el) <= contentH + 0.5;

  newPage();
  let guard = 0;
  while (queue.length && guard++ < 200_000) {
    const el = queue.shift()!;
    if (o.breakBefore?.(el) && [...body.children].some((c) => (c as HTMLElement).offsetHeight > 0)) newPage(el);
    body.append(el);
    if (fits(el)) continue;
    if (o.dropIfOverflow?.(el)) { el.style.display = 'none'; continue; }

    const alone = body.firstElementChild === el;
    const rest = split(el, top() + contentH, o);
    if (rest) {
      newPage(rest);
      queue.unshift(rest);
      continue;
    }
    // 劈不开：一整页都放不下的，就让这一页撑高
    if (alone) {
      newPage();
      continue;
    }
    // 整个挪到下一页；前面那个「要跟下一段走」的也一起带过去
    el.remove();
    queue.unshift(el);
    let prev = body.lastElementChild as HTMLElement | null;
    while (prev && prev !== body.firstElementChild && o.keepWithNext?.(prev, queue[0] ?? null)) {
      prev.remove();
      queue.unshift(prev);
      prev = body.lastElementChild as HTMLElement | null;
    }
    newPage();
  }

  // 末尾多出来的空页
  const last = target.lastElementChild;
  if (pages > 1 && last && !last.firstElementChild?.childElementCount) {
    last.remove();
    pages--;
  }
  return pages;
}

/**
 * 在 limitY（视口坐标）处把 el 劈成两半：前半段留在原位，返回后半段（已从 DOM 摘下）。
 * 劈不了（放不下第一行、或者没有可劈的东西）返回 null。
 */
function split(el: HTMLElement, limitY: number, o: PaginateOptions): HTMLElement | null {
  if (el.dataset.atomic === '1') return null;
  if (el.tagName === 'TABLE') return splitTable(el as HTMLTableElement, limitY);
  if (el.tagName === 'OL' || el.tagName === 'UL') return splitList(el, limitY);
  // 带表格的容器（比如包着表格的 div）不劈：表格里的行要按表格的规矩劈
  if (el.querySelector('table')) return null;
  return splitText(el, limitY, o);
}

function splitTable(t: HTMLTableElement, limitY: number): HTMLElement | null {
  const rows = [...t.rows];
  if (rows.length < 2) return null;
  let k = rows.findIndex((r) => r.getBoundingClientRect().bottom > limitY + 0.5);
  // 不劈在纵向合并的格子中间：上半张里有格子 rowspan 跨到第 k 行，下半张那几行就少一格，整行往左错位。
  // 往前退到合并开始的那一行；退到头就整张表挪到下一页
  const reach = (upTo: number) => {
    let end = -1;
    for (let r = 0; r < upTo; r++) for (const c of rows[r].cells) end = Math.max(end, r + c.rowSpan - 1);
    return end;
  };
  while (k > 0 && reach(k) >= k) k--;
  if (k <= 0) return null;
  const doc = t.ownerDocument;
  const rest = t.cloneNode(false) as HTMLTableElement;
  const tb = doc.createElement('tbody');
  for (const r of rows.slice(k)) tb.append(r);
  rest.append(tb);
  return rest;
}

/**
 * 列表按条目劈：后半截是一张新列表，有序列表的编号接着往下数（start 属性）。
 * 不按字劈 —— 劈在条目中间会让后半截凭空多出一个「1.」。
 */
function splitList(list: HTMLElement, limitY: number): HTMLElement | null {
  const items = [...list.children].filter((c) => c.tagName === 'LI') as HTMLElement[];
  if (items.length < 2) return null;
  const k = items.findIndex((li) => li.getBoundingClientRect().bottom > limitY + 0.5);
  if (k <= 0) return null;
  const rest = list.cloneNode(false) as HTMLElement;
  for (const li of items.slice(k)) rest.append(li);
  if (list.tagName === 'OL') {
    const start = Number((list as HTMLOListElement).start || 1);
    (rest as HTMLOListElement).start = start + k;
  }
  rest.style.marginTop = '0';
  list.style.marginBottom = '0';
  return rest;
}

function splitText(el: HTMLElement, limitY: number, o: PaginateOptions): HTMLElement | null {
  const doc = el.ownerDocument;
  const texts: Text[] = [];
  const walker = doc.createTreeWalker(el, NodeFilter.SHOW_TEXT);
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    // 公式里的字不能当劈点：劈开的 <math> 两半都画不出来
    if ((n.parentElement?.closest('math'))) continue;
    if (n.nodeValue) texts.push(n as Text);
  }
  const starts: number[] = [];
  let total = 0;
  for (const t of texts) { starts.push(total); total += t.length; }
  if (!total) return null;

  const at = (k: number): [Text, number] => {
    let i = starts.length - 1;
    while (i > 0 && starts[i] > k) i--;
    return [texts[i], Math.min(k - starts[i], texts[i].length)];
  };
  const range = doc.createRange();
  const bottomUpTo = (k: number) => {
    const [n, off] = at(k);
    range.setStart(el, 0);
    range.setEnd(n, off);
    const rects = range.getClientRects();
    let b = -Infinity;
    for (const r of rects) if (r.height > 0) b = Math.max(b, r.bottom);
    return b;
  };

  // 二分：最多能放到第几个字。区间 [0,k) 的底边随 k 单调不减，跨行时跳一格
  let lo = 0;
  let hi = total;
  while (lo < hi) {
    const mid = Math.ceil((lo + hi) / 2);
    if (bottomUpTo(mid) <= limitY + 0.5) lo = mid;
    else hi = mid - 1;
  }
  const k = lo;
  if (k <= 0 || k >= total) return null;

  const [n, off] = at(k);
  const cut = doc.createRange();
  cut.setStart(el, 0);
  cut.setEnd(n, off);
  const first = el.cloneNode(false) as HTMLElement;
  first.append(cut.extractContents());
  el.before(first);

  // 前半段：最后一行不是真正的段尾，两端对齐时照样撑满；段后距归后半段
  const cs = el.ownerDocument.defaultView!.getComputedStyle(el);
  if (cs.textAlign === 'justify') first.style.textAlignLast = 'justify';
  first.style.marginBottom = '0';
  first.style.paddingBottom = '0';
  // 后半段：接着上一页写，不再首行缩进、不再有段前距
  el.style.textIndent = '0';
  el.style.marginTop = '0';
  el.style.paddingTop = '0';
  o.onSplit?.(first, el);
  el.remove();
  return el;
}
