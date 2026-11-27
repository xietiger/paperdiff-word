/**
 * 「已补发注册积分」提示（浏览器专用）：2026-10-03 注册赠送从 100 提到 500，
 * 老用户补发了差额，回来时弹一次告诉他们。
 *
 * 六个网页（主站 + 五个子站）拿到 /api/me 后都调一下 —— 老用户可能从书签直接进子站。
 * 服务端只在补发后 30 天内带 signupTopup；每台设备每个账号只弹一次，记在 localStorage。
 * 自带样式，类名带 tw-tn- 前缀，跟 charge-dialog 同一个做法。
 *
 * 依赖 DOM，不从 index.ts 导出，走 `@toword/shared/topup-notice` 子路径。
 */
import { SIGNUP_BONUS } from './credits.ts';

export interface TopupNoticeMe {
  loggedIn: boolean;
  userId?: string;
  balance?: number;
  signupTopup?: number;
}

const CSS = `
.tw-tn-mask{position:fixed;inset:0;z-index:9999;display:grid;place-items:center;
  background:rgba(28,40,90,.32);backdrop-filter:blur(4px);}
.tw-tn{width:min(400px,92vw);background:#fff;border-radius:16px;border:1px solid rgba(24,34,76,.09);
  box-shadow:0 30px 80px rgba(28,40,90,.22);color:#131c36;text-align:center;padding:28px 24px 22px;
  font:14px/1.7 -apple-system,BlinkMacSystemFont,'PingFang SC','Microsoft YaHei',sans-serif;}
.tw-tn-eyebrow{display:inline-block;font-size:12px;letter-spacing:.08em;color:#4a57d8;
  background:#eef0fd;border-radius:999px;padding:2px 10px;margin-bottom:10px;}
.tw-tn-num{font-size:40px;font-weight:700;line-height:1.1;color:#4a57d8;font-variant-numeric:tabular-nums;}
.tw-tn-num small{font-size:15px;font-weight:600;margin-left:4px;}
.tw-tn-title{margin:6px 0 10px;font-size:16px;font-weight:600;}
.tw-tn-text{margin:0;color:#4b5578;font-size:13.5px;}
.tw-tn-bal{margin:10px 0 0;color:#66719a;font-size:12.5px;}
.tw-tn-ok{margin-top:18px;width:100%;border:none;border-radius:10px;padding:10px 0;cursor:pointer;
  background:#4a57d8;color:#fff;font:600 14px -apple-system,'PingFang SC',sans-serif;}
.tw-tn-ok:hover{filter:brightness(.95);}
`;

function ensureCss(): void {
  if (document.getElementById('tw-tn-css')) return;
  const s = document.createElement('style');
  s.id = 'tw-tn-css';
  s.textContent = CSS;
  document.head.append(s);
}

const seenKey = (userId: string) => `toword.topupSeen.${userId}`;

/** 有补发、这台设备上这个账号还没弹过，就弹一次。否则什么都不做。 */
export function showTopupNotice(me: TopupNoticeMe): void {
  if (!me.loggedIn || !me.userId || !me.signupTopup) return;
  const key = seenKey(me.userId);
  try {
    if (localStorage.getItem(key)) return;
    // 弹出来就算看过：用户点开别的页面也不再追着弹
    localStorage.setItem(key, '1');
  } catch {
    return; // 隐私模式等存不了的情况，宁可不弹，免得每次刷新都弹
  }

  ensureCss();
  const mask = document.createElement('div');
  mask.className = 'tw-tn-mask';
  mask.innerHTML = `
    <div class="tw-tn" role="dialog" aria-modal="true" aria-label="注册积分已补发">
      <span class="tw-tn-eyebrow">老用户福利</span>
      <div class="tw-tn-num">+${me.signupTopup}<small>积分</small></div>
      <p class="tw-tn-title">注册赠送已升级到 ${SIGNUP_BONUS} 积分</p>
      <p class="tw-tn-text">新用户注册现在送 ${SIGNUP_BONUS} 积分，老用户不吃亏 ——<br />已为你补发 ${me.signupTopup} 积分，可在积分明细里查看。</p>
      ${typeof me.balance === 'number' ? `<p class="tw-tn-bal">当前余额 ${me.balance} 积分</p>` : ''}
      <button type="button" class="tw-tn-ok">知道了</button>
    </div>`;
  document.body.append(mask);

  const close = () => {
    mask.remove();
    document.removeEventListener('keydown', onKey);
  };
  const onKey = (e: KeyboardEvent) => { if (e.key === 'Escape') close(); };
  document.addEventListener('keydown', onKey);
  mask.addEventListener('click', (e) => { if (e.target === mask) close(); });
  const ok = mask.querySelector<HTMLButtonElement>('.tw-tn-ok')!;
  ok.onclick = close;
  ok.focus();
}
