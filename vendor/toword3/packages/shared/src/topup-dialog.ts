/**
 * 充值弹窗（浏览器专用）：论文翻译、交叉引用、文献综述三个子站共用。
 *
 * 行为和格式转换 / 一键排版 ui/account.ts 里的 openTopup 一致（那两份是各自的副本，长相、流程都对齐）：
 *   - 网页微信支付开着：点一档直接下单出付款码（/api/pay/web/create），每 3 秒查单，到账关弹窗；
 *     还能填自定义金额（1–2000 元）
 *   - 没开：出这一档的小程序充值码（/api/pay/topup-code），每 3 秒看一次余额，变多了就算到账；
 *     带档位的码生成不了时退到主站那张固定小程序码
 *   - 没登录：先去主站登录，回跳地址带 ?topup=档位，回来 takeResumePlan() 接着打开这一档
 *   - 在小程序 web-view 里：不许出网页付款码，只引导去小程序充值
 *   - 本地联调（PAY_MODE=mock）：出「模拟到账」按钮
 * 档位用 TOPUP_PLANS，和小程序充值页同一套（2 元档挂「尝鲜」，赠送比例最高的挂「最划算」）。
 *
 * 子站的样式表各不相同、也没有弹窗组件，所以和 charge-dialog.ts 一样自带一份样式（注入一次，
 * 类名都带 tw-td- 前缀），强调色由调用方传进来。
 *
 * 依赖 DOM，不从 index.ts 导出，走 `@toword/shared/topup-dialog` 子路径。
 */
import {
  CREDITS_PER_YUAN, CUSTOM_TOPUP, IOS_TOPUP_NOTE_HTML, RESUME_TOPUP_PARAM, TOPUP_PLANS, WEBPAY_IOS_NOTE_HTML,
  customPlan, planFromCode, yuan, type TopupPlan,
} from './credits.ts';
import { qrSvg } from './qr.ts';

export interface TopupDialogOptions {
  /** 后端地址（各子站 api.ts 里的 BASE，同域部署时是空串） */
  apiBase: string;
  /** 主站地址：去登录、退到固定小程序码都用它 */
  portal: string;
  /** 强调色（价格、选中档位、主按钮），各子站用自己的主题色 */
  accent: string;
  /** 现在登没登录。没登录点了某一档就先去登录 */
  loggedIn: boolean;
  /** 顶上那句提醒，比如「本篇需要 120 积分，当前余额 30」 */
  reason?: string;
  /** 打开后直接选中这一档（登录回来接着充值） */
  autoPlan?: string;
  /** 到账了：新余额。子站拿去刷新顶栏 */
  onPaid: (balance: number) => void;
  /** 本地开发（import.meta.env.DEV）：允许出「模拟到账」按钮 */
  dev?: boolean;
}

const CSS = `
.tw-td-mask{position:fixed;inset:0;z-index:9999;display:grid;place-items:center;
  background:rgba(28,40,90,.32);backdrop-filter:blur(4px);}
.tw-td{--tw-td-soft:color-mix(in srgb,var(--tw-td-accent) 9%,#fff);
  width:min(760px,94vw);max-height:88vh;overflow:auto;background:#fff;border-radius:20px;
  border:1px solid rgba(24,34,76,.08);box-shadow:0 30px 80px rgba(28,40,90,.24);color:#131c36;
  font:14px/1.6 -apple-system,BlinkMacSystemFont,'PingFang SC','Microsoft YaHei',sans-serif;}
/* 标题栏：标题 + 一行灰色副标题，右上角圆形关闭键 */
.tw-td-head{display:flex;align-items:flex-start;justify-content:space-between;gap:16px;padding:20px 24px 0;}
.tw-td-title{font-size:18px;font-weight:700;line-height:1.4;}
.tw-td-subtitle{margin-top:2px;font-size:12.5px;color:#66719a;}
.tw-td-x{flex-shrink:0;width:30px;height:30px;border-radius:50%;border:none;cursor:pointer;
  background:#f4f6fd;color:#66719a;font-size:18px;line-height:30px;text-align:center;padding:0;}
.tw-td-x:hover{background:#e9edf8;color:#27324f;}
.tw-td-body{padding:18px 24px 22px;}
.tw-td-hint{margin:0 0 12px;font-size:13px;color:#46527a;line-height:1.7;}
.tw-td-warn{margin:0 0 16px;padding:10px 12px;border-radius:10px;font-size:13px;line-height:1.7;
  color:#b0700f;background:#fdf3e2;border:1px solid #f0d5a6;}
/* 档位：所有档并排一行（列数 = 档数，见 --tw-td-n）；窄屏（手机）退回两列 */
.tw-td-plans{display:grid;grid-template-columns:repeat(var(--tw-td-n,4),minmax(0,1fr));gap:12px;padding-top:8px;}
@media (max-width:560px){.tw-td-plans{grid-template-columns:repeat(2,1fr);row-gap:18px;}}
/* 卡片居中排：大号积分数 → 一行小字（赠送 / 约几篇）→ 底部价格胶囊。主角是「能拿到多少积分」 */
.tw-td-plan{position:relative;display:flex;flex-direction:column;align-items:center;min-width:0;
  padding:20px 10px 12px;border-radius:14px;cursor:pointer;font:inherit;color:#131c36;text-align:center;
  border:1.5px solid rgba(24,34,76,.1);background:#fff;transition:transform .15s,box-shadow .15s,border-color .15s,background .15s;}
.tw-td-plan:hover{transform:translateY(-2px);border-color:color-mix(in srgb,var(--tw-td-accent) 45%,#fff);
  box-shadow:0 12px 26px rgba(28,40,90,.1);}
.tw-td-plan.on{border-color:var(--tw-td-accent);background:var(--tw-td-soft);
  box-shadow:0 0 0 3px color-mix(in srgb,var(--tw-td-accent) 16%,transparent);}
/* 数字在上、「积分」在下：五档挤一行时 11,500 这种五位数和「积分」排一行会贴边，上下排各种宽度都整齐 */
.tw-td-pts{display:flex;flex-direction:column;align-items:center;line-height:1.25;white-space:nowrap;}
.tw-td-pts b{font-size:22px;font-weight:800;letter-spacing:-.02em;font-variant-numeric:tabular-nums;}
.tw-td-pts span{font-size:12px;color:#66719a;}
.tw-td-note{margin-top:3px;min-height:1.6em;font-size:11.5px;color:#8b94b6;white-space:nowrap;}
.tw-td-note.bonus{color:#1f9d63;font-weight:600;}
.tw-td-price{margin-top:auto;width:100%;padding:5px 0;border-radius:999px;font-size:15px;font-weight:700;
  color:var(--tw-td-accent);background:var(--tw-td-soft);font-variant-numeric:tabular-nums;}
.tw-td-note + .tw-td-price{margin-top:12px;}
.tw-td-plan.on .tw-td-price{color:#fff;background:var(--tw-td-accent);}
/* 赠送比例最高的那档：金色「最划算」角标 */
.tw-td-tag{position:absolute;top:-10px;left:50%;transform:translateX(-50%);padding:1px 10px;border-radius:999px;
  font-size:10.5px;font-weight:700;letter-spacing:.04em;white-space:nowrap;color:#3b2a06;
  background:linear-gradient(135deg,#f2c86a,#dda63c);box-shadow:0 4px 10px rgba(221,166,60,.3);}
.tw-td-tag.trial{color:#fff;background:var(--tw-td-accent);box-shadow:0 4px 10px color-mix(in srgb,var(--tw-td-accent) 30%,transparent);}
.tw-td-how{margin:14px 0 0;text-align:center;font-size:12.5px;color:#66719a;}
.tw-td-custom{display:flex;gap:8px;margin-top:14px;}
.tw-td-custom[hidden]{display:none;}
.tw-td-custom input{flex:1;min-width:0;height:40px;padding:0 14px;border-radius:10px;font:inherit;color:#131c36;
  border:1.5px solid rgba(24,34,76,.12);background:#fff;}
.tw-td-custom input:focus{outline:none;border-color:var(--tw-td-accent);
  box-shadow:0 0 0 3px color-mix(in srgb,var(--tw-td-accent) 16%,transparent);}
.tw-td-btn{height:40px;padding:0 18px;border-radius:10px;border:1px solid transparent;cursor:pointer;white-space:nowrap;
  font:600 13px -apple-system,'PingFang SC',sans-serif;background:var(--tw-td-accent);color:#fff;}
.tw-td-btn:disabled{opacity:.45;cursor:default;}
.tw-td-status{margin-top:16px;padding-top:16px;border-top:1px solid rgba(24,34,76,.08);}
.tw-td-status[hidden]{display:none;}
.tw-td-status .tw-td-btn{display:block;margin:12px auto 0;}
.tw-td-qr{display:flex;justify-content:center;margin-bottom:10px;}
.tw-td-qr img{display:block;width:180px;height:180px;border-radius:12px;border:1px solid rgba(24,34,76,.09);}
.tw-td-qr svg{display:block;width:170px;height:170px;border-radius:8px;background:#fff;}
.tw-td-lead{text-align:center;}
/* 苹果设备的说明：底部一行灰色脚注，不再用大块橙色框抢走档位的注意力 */
.tw-td-ios{margin:16px 0 0;padding-top:12px;border-top:1px dashed rgba(24,34,76,.14);
  font-size:11.5px;line-height:1.7;color:#8b94b6;}
.tw-td-ios b{color:#66719a;font-weight:600;}
`;

function ensureCss(): void {
  if (document.getElementById('tw-td-css')) return;
  const s = document.createElement('style');
  s.id = 'tw-td-css';
  s.textContent = CSS;
  document.head.append(s);
}

const esc = (s: string) => s.replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`);

/** 在小程序 web-view 里：那里不许出网页付款码，只能引导回小程序充值 */
const inMiniProgram = (): boolean =>
  (window as any).__wxjs_environment === 'miniprogram' || /miniProgram/i.test(navigator.userAgent);

/**
 * 登录回来接着充值：地址上有 ?topup=档位 就取出来（并从地址栏去掉），没有返回 null。
 * 子站拿到登录态后调一次，有值就 openTopupDialog({ autoPlan })
 */
export function takeResumePlan(): string | null {
  const u = new URL(location.href);
  const code = u.searchParams.get(RESUME_TOPUP_PARAM);
  if (!code) return null;
  u.searchParams.delete(RESUME_TOPUP_PARAM);
  history.replaceState(history.state, '', u.href);
  return planFromCode(code) ? code : null; // 固定档位或 custom-<元>
}

/** 当前在跑的到账轮询。换档位 / 关弹窗都要先停掉旧的 */
let pollTimer = 0;

export function openTopupDialog(o: TopupDialogOptions): void {
  ensureCss();

  // ── 请求：和各子站 api.ts 一样，带 cookie 打同一个后端
  const req = async <T>(path: string, body?: unknown): Promise<T> => {
    const r = await fetch(o.apiBase + path, {
      credentials: 'include',
      method: body === undefined ? 'GET' : 'POST',
      headers: body === undefined ? undefined : { 'content-type': 'application/json' },
      body: body === undefined ? undefined : JSON.stringify(body),
    });
    const data: any = await r.json().catch(() => ({}));
    if (!r.ok) throw new Error(data.error ?? `请求失败（${r.status}）`);
    return data as T;
  };
  const getMe = () => req<{ loggedIn: boolean; balance?: number }>('/api/me');
  const off = { enabled: false, mock: false };
  /** 网页支付开没开（主站 ui/topup.ts 同一个判断） */
  const cfgP: Promise<{ enabled: boolean; mock: boolean }> = inMiniProgram()
    ? Promise.resolve(off)
    : req<{ enabled: boolean; mock: boolean }>('/api/pay/web/config').catch(() => off);

  // ── 骨架
  const mask = document.createElement('div');
  mask.className = 'tw-td-mask';
  mask.style.setProperty('--tw-td-accent', o.accent);
  mask.innerHTML = `
    <div class="tw-td" role="dialog" aria-modal="true" aria-label="充值积分">
      <div class="tw-td-head">
        <div>
          <div class="tw-td-title">充值积分</div>
          <div class="tw-td-subtitle">1 元 = ${CREDITS_PER_YUAN} 积分 · 全站工具与微信小程序通用</div>
        </div>
        <button type="button" class="tw-td-x" aria-label="关闭">×</button>
      </div>
      <div class="tw-td-body">
        ${o.reason ? `<p class="tw-td-warn">${esc(o.reason)}</p>` : ''}
        <div class="tw-td-plans"></div>
        <p class="tw-td-how">点一档，用微信扫码打开小程序「toword」完成充值，付完本页自动到账</p>
        <div class="tw-td-custom" hidden>
          <input type="number" inputmode="numeric" min="${CUSTOM_TOPUP.minYuan}" max="${CUSTOM_TOPUP.maxYuan}" step="1"
            placeholder="自定义金额（${CUSTOM_TOPUP.minYuan}–${CUSTOM_TOPUP.maxYuan} 元）" />
          <button type="button" class="tw-td-btn" disabled>扫码付款</button>
        </div>
        <div class="tw-td-status" hidden></div>
        <p class="tw-td-ios">${IOS_TOPUP_NOTE_HTML}</p>
      </div>
    </div>`;
  document.body.append(mask);

  const close = () => { clearInterval(pollTimer); mask.remove(); };
  mask.querySelector<HTMLButtonElement>('.tw-td-x')!.onclick = close;
  mask.onclick = (e) => { if (e.target === mask) close(); };

  const list = mask.querySelector<HTMLElement>('.tw-td-plans')!;
  list.style.setProperty('--tw-td-n', String(TOPUP_PLANS.length));
  const status = mask.querySelector<HTMLElement>('.tw-td-status')!;
  const custom = mask.querySelector<HTMLElement>('.tw-td-custom')!;
  const customIn = custom.querySelector('input')!;
  const customGo = custom.querySelector('button')!;

  /** 到账：刷新子站顶栏、关弹窗 */
  const paid = (balance: number) => { o.onPaid(balance); close(); };

  // 网页支付开了：点一档直接出微信付款码（没登录先去登录）；说法跟着换
  void cfgP.then((cfg) => {
    if (!cfg.enabled) {
      // 没开：只能去小程序充，只摆小程序里真买得到的档位（主站首页同一个做法）。虚拟支付下，
      // 没在公众平台配道具的档位服务端不下发 —— 摆出来的话用户扫码进去找不到这一档。问不到就照摆
      void req<{ plans: { code: string }[] }>('/api/pay/plans').then(({ plans }) => {
        const sellable = new Set(plans.map((x) => x.code));
        if (!sellable.size) return;
        for (const el of list.querySelectorAll<HTMLElement>('[data-plan]')) {
          if (!sellable.has(el.dataset.plan!)) el.remove();
        }
        list.style.setProperty('--tw-td-n', String(list.children.length));
      }).catch(() => {});
      return;
    }
    mask.querySelector('.tw-td-how')!.textContent = '点一档，用微信扫码付款，付完本页自动到账';
    mask.querySelector('.tw-td-ios')!.innerHTML = WEBPAY_IOS_NOTE_HTML;
    custom.hidden = false;
  });

  // 网页支付：直接出付款码；没登录先去登录，回来接着付（?topup=档位）
  const pay = (p: TopupPlan) => {
    if (o.loggedIn) { showPayCode(p); return; }
    close();
    const back = new URL(location.href);
    back.searchParams.set(RESUME_TOPUP_PARAM, p.code);
    location.assign(`${o.portal}#/login?from=${encodeURIComponent(back.href)}`);
  };

  /** 赠送比例最高的那档挂「最划算」（没有赠送的档就都不挂） */
  const rate = (p: TopupPlan) => p.bonus / p.credits;
  const best = TOPUP_PLANS.reduce<TopupPlan | null>((a, p) => (p.bonus && (!a || rate(p) > rate(a)) ? p : a), null);
  /** 最便宜那档、而且是 5 元以下的小额试用档才挂「尝鲜」（和小程序充值页 pages/topup 同一个判断） */
  const trial = TOPUP_PLANS[0] && TOPUP_PLANS[0].amountFen < 500 ? TOPUP_PLANS[0] : null;
  const num = (n: number) => n.toLocaleString('en-US');
  /** ￥50 而不是 ￥50.00：整元就不写小数 */
  const price = (fen: number) => (fen % 100 ? yuan(fen) : String(fen / 100));

  for (const p of TOPUP_PLANS) {
    const card = document.createElement('button');
    card.type = 'button';
    card.className = 'tw-td-plan';
    card.dataset.plan = p.code;
    card.innerHTML = `
      ${p === best ? '<span class="tw-td-tag">最划算</span>' : p === trial ? '<span class="tw-td-tag trial">尝鲜</span>' : ''}
      <div class="tw-td-pts"><b>${num(p.credits + p.bonus)}</b><span>积分</span></div>
      <div class="tw-td-note${p.bonus ? ' bonus' : ''}">${p.bonus ? `含赠送 ${num(p.bonus)}` : (p.hint ?? '')}</div>
      <div class="tw-td-price">￥${price(p.amountFen)}</div>`;
    card.onclick = () => {
      for (const c of list.children) c.classList.toggle('on', c === card);
      void cfgP.then((cfg) => { if (cfg.enabled) pay(p); else showTopupCode(p); });
    };
    list.append(card);
  }

  // 自定义金额：只有网页支付收得了任意金额，开通了才摆（见上面 cfgP）
  let customP: TopupPlan | undefined;
  customIn.oninput = () => {
    customP = customIn.value.trim() ? customPlan(Number(customIn.value)) : undefined;
    customGo.disabled = !customP;
    customGo.textContent = customP ? `扫码付款 · 得 ${customP.credits} 积分` : '扫码付款';
  };
  customGo.onclick = () => {
    if (!customP) return;
    for (const c of list.children) c.classList.remove('on');
    pay(customP);
  };
  customIn.onkeydown = (e) => { if (e.key === 'Enter') customGo.click(); };

  /**
   * 网页直接付款：下单 → 画付款码 → 每 3 秒查一次单 → 到账。
   * 查单走 /api/pay/sync，服务端没收到支付通知时会去微信查单兜底。
   */
  function showPayCode(p: TopupPlan): void {
    clearInterval(pollTimer);
    status.hidden = false;
    status.dataset.plan = p.code;
    status.innerHTML = `
      <div class="tw-td-qr"><p class="tw-td-hint">正在生成付款码…</p></div>
      <p class="tw-td-hint tw-td-lead">打开<b>微信</b>用「扫一扫」付 ￥${yuan(p.amountFen)}，付完本页余额自动刷新。<br>
        付款码 30 分钟内有效。</p>`;
    const box = status.querySelector<HTMLElement>('.tw-td-qr')!;
    const current = () => status.isConnected && status.dataset.plan === p.code; // 没关弹窗、也没换档

    void req<{ outTradeNo: string; codeUrl: string | null; mock: boolean; expiresAt: number }>(
      '/api/pay/web/create', { planCode: p.code },
    ).then((ord) => {
      if (!current()) return;
      if (ord.mock) {
        // 本地 PAY_MODE=mock：没有真付款码，给个按钮走和真实通知同一个入账函数
        box.innerHTML = '<p class="tw-td-hint">本地模拟支付，不会真的扣款</p>';
        const b = document.createElement('button');
        b.type = 'button';
        b.className = 'tw-td-btn';
        b.textContent = '模拟付款成功';
        b.onclick = async () => {
          b.disabled = true;
          const r = await req<{ balance: number }>('/api/pay/mock-pay', { outTradeNo: ord.outTradeNo });
          paid(r.balance);
        };
        status.append(b);
        return;
      }
      box.innerHTML = qrSvg(ord.codeUrl!);
      const timer = window.setInterval(async () => {
        if (!current() || Date.now() > ord.expiresAt) return clearInterval(timer);
        const s = await req<{ status: string; balance: number }>('/api/pay/sync', { outTradeNo: ord.outTradeNo })
          .catch(() => null);
        if (s?.status !== 'paid') return;
        clearInterval(timer);
        paid(s.balance);
      }, 3000);
      pollTimer = timer;
    }).catch((e: Error) => {
      if (current()) box.innerHTML = `<p class="tw-td-hint">${esc(e.message)}</p>`;
    });
  }

  /**
   * 网页支付没开：出这一档的小程序充值码，并轮询余额，变多了就算到账。
   * 积分只能在小程序里充（虚拟支付是小程序独占能力），所以这里不下单。
   */
  function showTopupCode(p: TopupPlan): void {
    clearInterval(pollTimer);
    status.hidden = false;
    status.dataset.plan = p.code;
    status.innerHTML = `
      <div class="tw-td-qr">
        <img src="${o.apiBase}/api/pay/topup-code?plan=${encodeURIComponent(p.code)}" alt="toword 小程序充值码" width="180" height="180" />
      </div>
      <p class="tw-td-hint tw-td-lead">用<b>微信扫码</b>，打开小程序「toword」的充值页，已为你选好 ￥${yuan(p.amountFen)} 这一档。<br>
        付完本页余额自动刷新。扫不了码：微信里搜索小程序「toword」→ 底部「充值」。</p>`;

    // 带档位的码生成不了（本地没配 AppSecret、微信接口抽风）：退到主站那张固定小程序码；再不行只留文字
    const img = status.querySelector('img')!;
    let fellBack = false;
    img.onerror = () => {
      if (!fellBack) {
        fellBack = true;
        img.src = `${o.portal.replace(/\/$/, '')}/mp-code.jpg`;
        status.querySelector('.tw-td-lead')!.innerHTML =
          `用<b>微信扫码</b>打开小程序「toword」，点底部「充值」，选 ￥${yuan(p.amountFen)} 这一档。<br>付完本页余额自动刷新。`;
        return;
      }
      status.querySelector('.tw-td-qr')?.remove();
    };

    // 本地联调且后端开着模拟支付（PAY_MODE=mock）才给「模拟到账」
    if (o.dev) {
      void req<{ mock: boolean }>('/api/pay/plans').then((r) => {
        if (!r.mock || status.dataset.plan !== p.code) return;
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'tw-td-btn';
        btn.textContent = '本地模拟到账';
        btn.onclick = async () => {
          btn.disabled = true;
          try {
            const ord = await req<{ outTradeNo: string }>('/api/pay/create', { planCode: p.code });
            const r2 = await req<{ balance: number }>('/api/pay/mock-pay', { outTradeNo: ord.outTradeNo });
            paid(r2.balance);
          } catch (e) {
            btn.disabled = false;
            btn.textContent = `模拟失败：${(e as Error).message}`;
          }
        };
        status.append(btn);
      }).catch(() => {});
    }

    // 到账检测：记下现在的余额，之后每 3 秒看一次，变多了就算到账；五分钟没动静就别再问了
    void getMe().then((me0) => {
      if (!me0.loggedIn || !status.isConnected) return;
      const start = me0.balance ?? 0;
      const timer = window.setInterval(async () => {
        if (!status.isConnected) return clearInterval(timer);
        const now = await getMe().catch(() => null);
        if (!now?.loggedIn || (now.balance ?? 0) <= start) return;
        clearInterval(timer);
        paid(now.balance ?? 0);
      }, 3000);
      pollTimer = timer;
      window.setTimeout(() => clearInterval(timer), 5 * 60_000);
    }).catch(() => {});
  }

  // 登录回来接着充值：选中那一档；自定义金额就把数填回去再出码
  if (o.autoPlan) {
    const card = list.querySelector<HTMLButtonElement>(`[data-plan="${o.autoPlan}"]`);
    if (card) card.click();
    else {
      const p = planFromCode(o.autoPlan);
      if (p) {
        void cfgP.then((cfg) => {
          if (!cfg.enabled) return;
          customIn.value = String(p.amountFen / 100);
          customIn.dispatchEvent(new Event('input'));
          pay(p);
        });
      }
    }
  }
}
