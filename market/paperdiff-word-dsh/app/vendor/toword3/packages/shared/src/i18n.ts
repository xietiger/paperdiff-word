/**
 * 中英切换（2026-10-12 起）。
 *
 * 做法是「对照表 + 翻页面上的字」，而不是把每一句文案都改成 t('key')：
 * 网页端六个站一万多行界面代码，文案散在 HTML、模板字符串、textContent 赋值里，
 * 全改成取 key 动的地方太多，漏一处就是半句中文。这里只在页面渲染好之后，
 * 按对照表把文本节点和几个属性（placeholder / title / aria-label / alt）换成英文，
 * 再用 MutationObserver 盯着之后动态插进来的内容。中文仍是唯一的源文案。
 *
 * 对照表按「文本节点」查，不按整段：`打开<b>微信</b>扫码` 是三个节点，要三条
 * （「打开」「微信」「扫码」），英文里需要的空格写进译文首尾（"Open " 之类）。
 * 带数字的句子写进 patterns（正则），比如「60s 后重发」。查不到的原样不动 ——
 * 所以英文页面上剩的中文，就是对照表里还没收的句子，补一条即可。
 *
 * 不翻的地方：用户自己的内容（编辑器、预览、上传文档）—— 容器挂 translate="no"
 * 或 data-no-i18n；textarea / contenteditable / script / style 一律跳过。
 *
 * 语言存 localStorage（toword.lang），生产环境六个站同源，切一次全站跟着变。
 * 首屏防闪：各站 index.html 的 <head> 里有一小段内联脚本，英文时先把页面藏起来，
 * startI18n 翻完第一遍再放出来（脚本挂了 1.5 秒后也会自己放出来）。
 */

export type Lang = 'zh' | 'en';

const KEY = 'toword.lang';

export function getLang(): Lang {
  try {
    const q = new URL(location.href).searchParams.get('lang');
    if (q === 'en' || q === 'zh') return q;
    return localStorage.getItem(KEY) === 'en' ? 'en' : 'zh';
  } catch {
    return 'zh';
  }
}

function saveLang(l: Lang): void {
  try { localStorage.setItem(KEY, l); } catch { /* 隐私模式存不了就只管这一页 */ }
}

/** 函数返回 null 表示「这句我不管」，接着试下一条 */
export type Pattern = [RegExp, string | ((...m: string[]) => string | null)];

export interface Dict {
  /** 中文（首尾去空白、中间空白压成一个空格）→ 英文 */
  exact: Record<string, string>;
  patterns?: Pattern[];
}

const dicts: Dict[] = [];
let lang: Lang = 'zh';
let started = false;

/** 再挂一份对照表（共享弹窗、各站自己的），后挂的优先 */
export function addDict(d: Dict): void {
  dicts.unshift(d);
}

const norm = (s: string) => s.replace(/\s+/g, ' ').trim();
const HAS_CJK = /[　-〿一-鿿＀-￯]/;

function lookup(key: string): string | null {
  for (const d of dicts) {
    const hit = d.exact[key];
    if (hit != null) return hit;
  }
  for (const d of dicts) {
    for (const [re, to] of d.patterns ?? []) {
      const m = key.match(re);
      if (m && m[0] === key) {
        if (typeof to === 'string') return key.replace(re, to);
        const r = to(...(m as unknown as string[]));
        if (r != null) return r;
      }
    }
  }
  return null;
}

/** 对照表里查一句，查不到原样返回。给 patterns 里的函数用：「「一键排版」将消耗」这种句子里夹着的词也要翻 */
export function tr(zh: string): string {
  return lookup(norm(zh)) ?? zh;
}

/** 代码里直接要一句英文用（原生 prompt / confirm、document.title 之类 DOM 观察不到的地方） */
export function t(zh: string): string {
  if (lang !== 'en') return zh;
  return lookup(norm(zh)) ?? zh;
}

// ───────── 翻文本节点与属性

/** 每个被翻过的文本节点记下原文和译文：切回中文时还原；代码改了它的字，就把新字当原文 */
const textOrig = new WeakMap<Text, { zh: string; en: string }>();
const textTouched = new Set<Text>();
const ATTRS = ['placeholder', 'title', 'aria-label', 'alt', 'label'] as const;
const attrOrig = new WeakMap<Element, Map<string, { zh: string; en: string }>>();
const attrTouched = new Set<Element>();

const SKIP_TAGS = new Set(['SCRIPT', 'STYLE', 'TEXTAREA', 'NOSCRIPT', 'CODE', 'PRE']);

function skipped(el: Element | null): boolean {
  for (let e = el; e; e = e.parentElement) {
    if (SKIP_TAGS.has(e.tagName)) return true;
    if (e.getAttribute('translate') === 'no' || e.hasAttribute('data-no-i18n')) return true;
    if ((e as HTMLElement).isContentEditable) return true;
  }
  return false;
}

function translateText(n: Text): void {
  const v = n.nodeValue ?? '';
  const rec = textOrig.get(n);
  if (rec && v === rec.en) return; // 自己刚写进去的
  if (!HAS_CJK.test(v)) return;
  const key = norm(v);
  const en = lookup(key);
  if (en == null) return;
  const lead = /^\s*/.exec(v)![0];
  const tail = /\s*$/.exec(v)![0];
  const out = (lead && !/^\s/.test(en) ? ' ' : '') + en + (tail && !/\s$/.test(en) ? ' ' : '');
  textOrig.set(n, { zh: v, en: out });
  textTouched.add(n);
  n.nodeValue = out;
}

function translateAttrs(el: Element): void {
  for (const a of ATTRS) {
    const v = el.getAttribute(a);
    if (!v) continue;
    let m = attrOrig.get(el);
    const rec = m?.get(a);
    if (rec && v === rec.en) continue;
    if (!HAS_CJK.test(v)) continue;
    const en = lookup(norm(v));
    if (en == null) continue;
    if (!m) attrOrig.set(el, (m = new Map()));
    m.set(a, { zh: v, en });
    attrTouched.add(el);
    el.setAttribute(a, en);
  }
}

function walk(root: Node): void {
  if (root.nodeType === Node.TEXT_NODE) {
    if (!skipped(root.parentElement)) translateText(root as Text);
    return;
  }
  if (root.nodeType !== Node.ELEMENT_NODE && root.nodeType !== Node.DOCUMENT_NODE) return;
  const start = root.nodeType === Node.DOCUMENT_NODE ? (root as Document).documentElement : (root as Element);
  if (start.tagName === 'TEXTAREA' && !skipped(start.parentElement)) translateAttrs(start);
  if (skipped(start)) return;
  const tw = document.createTreeWalker(start, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT, {
    acceptNode(n) {
      if (n.nodeType === Node.ELEMENT_NODE) {
        const e = n as Element;
        // 输入框里是用户写的字，不翻；但它的 placeholder / aria-label 是我们的文案，要翻
        if (e.tagName === 'TEXTAREA') translateAttrs(e);
        if (SKIP_TAGS.has(e.tagName) || e.getAttribute('translate') === 'no'
          || e.hasAttribute('data-no-i18n') || (e as HTMLElement).isContentEditable) {
          return NodeFilter.FILTER_REJECT;
        }
      }
      return NodeFilter.FILTER_ACCEPT;
    },
  });
  if (start.nodeType === Node.ELEMENT_NODE) translateAttrs(start);
  for (let n = tw.nextNode(); n; n = tw.nextNode()) {
    if (n.nodeType === Node.TEXT_NODE) translateText(n as Text);
    else translateAttrs(n as Element);
  }
}

function restoreAll(): void {
  for (const n of textTouched) {
    const rec = textOrig.get(n);
    if (rec && n.nodeValue === rec.en) n.nodeValue = rec.zh;
    textOrig.delete(n);
  }
  textTouched.clear();
  for (const el of attrTouched) {
    for (const [a, rec] of attrOrig.get(el) ?? []) {
      if (el.getAttribute(a) === rec.en) el.setAttribute(a, rec.zh);
    }
    attrOrig.delete(el);
  }
  attrTouched.clear();
}

let titleZh = '';
function applyDocLang(): void {
  document.documentElement.lang = lang === 'en' ? 'en' : 'zh-CN';
  document.documentElement.classList.toggle('lang-en', lang === 'en');
  if (!titleZh) titleZh = document.title;
  document.title = lang === 'en' ? (lookup(norm(titleZh)) ?? titleZh) : titleZh;
}

const observer = typeof MutationObserver === 'undefined' ? null : new MutationObserver((records) => {
  if (lang !== 'en') return;
  for (const r of records) {
    if (r.type === 'characterData') {
      const n = r.target as Text;
      if (!skipped(n.parentElement)) translateText(n);
    } else if (r.type === 'attributes') {
      const el = r.target as Element;
      if (!skipped(el.tagName === 'TEXTAREA' ? el.parentElement : el)) translateAttrs(el);
    } else {
      for (const n of r.addedNodes) walk(n);
    }
  }
});

function observe(): void {
  observer?.observe(document.documentElement, {
    childList: true,
    subtree: true,
    characterData: true,
    attributes: true,
    attributeFilter: [...ATTRS],
  });
}

const listeners = new Set<(l: Lang) => void>();
/** 语言变了要自己重画的地方（比如按语言拼的句子）在这里登记 */
export function onLangChange(fn: (l: Lang) => void): void {
  listeners.add(fn);
}

export function setLang(l: Lang): void {
  if (l === lang) return;
  lang = l;
  saveLang(l);
  // 地址栏带着 ?lang= 的话一起改掉，不然刷新又回去了
  try {
    const u = new URL(location.href);
    if (u.searchParams.has('lang')) {
      u.searchParams.set('lang', l);
      history.replaceState(history.state, '', u.href);
    }
  } catch { /* ignore */ }
  applyDocLang();
  if (l === 'en') walk(document);
  else restoreAll();
  for (const b of toggles) paintToggle(b);
  for (const fn of listeners) fn(l);
}

/**
 * 各站在自己的界面代码跑完、首屏画好之后调一次。
 * ⚠️ 要放在「从页面上读文字拿去拼别的东西」的代码之后（比如主站顶栏下拉是从工具卡上现读名字的），
 * 否则读到的是英文、拼出来的新节点没有中文原文，切回中文时还原不了。
 */
export function startI18n(...ds: Dict[]): void {
  for (const d of ds) addDict(d);
  if (started) return;
  started = true;
  lang = getLang();
  if (lang === 'en') saveLang('en'); // ?lang=en 进来的，之后在站内跳转也保持英文
  applyDocLang();
  if (lang === 'en') walk(document);
  observe();
  carryLangAcrossPorts();
  document.documentElement.style.visibility = '';
  for (const b of toggles) paintToggle(b);
}

/**
 * 本地开发时主站和五个工具各占一个端口，localStorage 不互通，切了英文一点进工具又是中文。
 * 点去 localhost 另一个端口的链接时，在地址上带上 ?lang=。生产环境同源，用不着，也不会触发。
 */
function carryLangAcrossPorts(): void {
  const onClick = (e: Event) => {
    const a = (e.target as Element | null)?.closest?.('a[href]') as HTMLAnchorElement | null;
    if (!a) return;
    try {
      const u = new URL(a.href, location.href);
      const local = (h: string) => h === 'localhost' || h === '127.0.0.1';
      if (u.origin === location.origin || !local(u.hostname) || !local(location.hostname)) return;
      u.searchParams.set('lang', lang);
      a.href = u.href;
    } catch { /* ignore */ }
  };
  document.addEventListener('click', onClick, true);
  document.addEventListener('auxclick', onClick, true);
}

// ───────── 切换按钮

const toggles = new Set<HTMLButtonElement>();

const GLOBE = `<svg viewBox="0 0 24 24" width="15" height="15" aria-hidden="true" fill="none" stroke="currentColor"
  stroke-width="1.7" stroke-linecap="round"><circle cx="12" cy="12" r="9"/><path d="M3 12h18M12 3c2.6 2.7 3.9 5.7 3.9 9s-1.3 6.3-3.9 9M12 3c-2.6 2.7-3.9 5.7-3.9 9s1.3 6.3 3.9 9"/></svg>`;

function paintToggle(b: HTMLButtonElement): void {
  const cur = started ? lang : getLang();
  // 按钮上写的是「点了会变成什么」：中文页上写 EN，英文页上写 中文
  b.querySelector('.tw-lang-t')!.textContent = cur === 'en' ? '中文' : 'EN';
  b.setAttribute('aria-label', cur === 'en' ? '切换到中文' : 'Switch to English');
  b.title = cur === 'en' ? '切换到中文' : 'Switch to English';
}

const CSS = `
.tw-lang{display:inline-flex;align-items:center;gap:5px;flex-shrink:0;height:30px;padding:0 11px;
  border:1px solid rgba(74,87,216,.24);border-radius:999px;background:rgba(255,255,255,.72);
  color:#3340b8;font:600 12px/1 -apple-system,BlinkMacSystemFont,'Helvetica Neue','PingFang SC',system-ui,sans-serif;
  letter-spacing:.02em;cursor:pointer;white-space:nowrap;transition:background .18s,border-color .18s}
.tw-lang:hover{background:#fff;border-color:rgba(74,87,216,.5)}
.tw-lang svg{opacity:.8}
@media (max-width:600px){.tw-lang{padding:0 9px}.tw-lang svg{display:none}}`;

/** 造一颗「EN / 中文」按钮，各站自己决定放哪 */
export function langToggle(): HTMLButtonElement {
  if (!document.getElementById('tw-lang-css')) {
    const s = document.createElement('style');
    s.id = 'tw-lang-css';
    s.textContent = CSS;
    document.head.append(s);
  }
  const b = document.createElement('button');
  b.type = 'button';
  b.className = 'tw-lang';
  b.setAttribute('translate', 'no');
  b.innerHTML = `${GLOBE}<span class="tw-lang-t"></span>`;
  b.addEventListener('click', () => setLang((started ? lang : getLang()) === 'en' ? 'zh' : 'en'));
  toggles.add(b);
  paintToggle(b);
  return b;
}

export const isEn = (): boolean => (started ? lang : getLang()) === 'en';
