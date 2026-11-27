/**
 * 扣费确认弹窗（浏览器专用）：扣多少、现在有多少、扣完剩多少，用户点「确认」才继续。
 *
 * 论文翻译、交叉引用、文献综述三个子站共用 —— 它们各自的样式表不一样、也没有弹窗组件，
 * 所以这里自带一份样式（注入一次，类名都带 tw-cc- 前缀不撞车），强调色由调用方传进来。
 * 格式转换与一键排版用的是各自 ui/account.ts 里的同名函数，长相一致。
 *
 * 依赖 DOM，不从 index.ts 导出，走 `@toword/shared/charge-dialog` 子路径。
 */

export interface ChargeDialogOptions {
  /** 动作名，如「论文翻译」 */
  action: string;
  cost: number;
  balance: number;
  /** 补一句计费规则 */
  note?: string;
  /** 需要在扣费前重点展示的交付说明 */
  highlight?: string;
  /** 强调色（确认按钮、扣分数字），各子站用自己的主题色 */
  accent: string;
  /** 用户点了「确认」。在按钮点击里同步调用 */
  onConfirm: () => void;
  /** 余额不够时「去充值」按钮做什么 */
  onTopup: () => void;
}

const CSS = `
.tw-cc-mask{position:fixed;inset:0;z-index:9999;display:grid;place-items:center;
  background:rgba(28,40,90,.32);backdrop-filter:blur(4px);}
.tw-cc{width:min(440px,92vw);background:#fff;border-radius:16px;border:1px solid rgba(24,34,76,.09);
  box-shadow:0 30px 80px rgba(28,40,90,.22);color:#131c36;
  font:14px/1.6 -apple-system,BlinkMacSystemFont,'PingFang SC','Microsoft YaHei',sans-serif;}
.tw-cc-head{display:flex;align-items:center;justify-content:space-between;padding:14px 20px;
  border-bottom:1px solid rgba(24,34,76,.09);font-weight:600;}
.tw-cc-x{border:none;background:none;color:#8b94b6;font-size:18px;line-height:1;cursor:pointer;padding:2px 4px;}
.tw-cc-body{padding:18px 20px 20px;}
.tw-cc-lead{margin:0 0 12px;font-size:15px;}
.tw-cc-lead b{color:var(--tw-cc-accent);font-size:18px;margin:0 2px;}
.tw-cc-highlight{display:flex;align-items:center;gap:10px;margin:0 0 12px;padding:11px 12px;
  border:1px solid color-mix(in srgb,var(--tw-cc-accent) 24%,#fff);border-radius:10px;
  background:color-mix(in srgb,var(--tw-cc-accent) 7%,#fff);}
.tw-cc-highlight span{display:inline-flex;flex-shrink:0;align-items:center;justify-content:center;
  border-radius:5px;background:var(--tw-cc-accent);padding:2px 5px;color:#fff;
  font:700 9px/1.5 ui-monospace,SFMono-Regular,Menlo,monospace;letter-spacing:.06em;}
.tw-cc-highlight p{margin:0;font-size:12.5px;font-weight:500;line-height:1.65;color:#27324f;white-space:pre-line;}
.tw-cc-rows{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:12px;}
.tw-cc-rows>div{display:flex;flex-direction:column;gap:2px;padding:10px 12px;border-radius:10px;
  background:#f4f6fd;border:1px solid rgba(24,34,76,.09);}
.tw-cc-rows span{font-size:12px;color:#66719a;}
.tw-cc-rows b{font-size:17px;font-variant-numeric:tabular-nums;}
.tw-cc-rows b.neg{color:#c0392f;font-size:15px;}
.tw-cc-note{margin:0;font-size:12.5px;color:#66719a;line-height:1.7;}
.tw-cc-actions{display:flex;justify-content:flex-end;gap:8px;margin-top:18px;}
.tw-cc-actions button{font:500 13px -apple-system,'PingFang SC',sans-serif;padding:8px 16px;border-radius:10px;
  cursor:pointer;border:1px solid rgba(24,34,76,.16);background:#fff;color:#27324f;}
.tw-cc-actions button.ok{border-color:transparent;background:var(--tw-cc-accent);color:#fff;font-weight:600;}
.tw-cc-actions button:hover{filter:brightness(.97);}
`;

function ensureCss(): void {
  if (document.getElementById('tw-cc-css')) return;
  const s = document.createElement('style');
  s.id = 'tw-cc-css';
  s.textContent = CSS;
  document.head.append(s);
}

const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]!));

export function confirmCharge(o: ChargeDialogOptions): void {
  ensureCss();
  const enough = o.balance >= o.cost;
  const mask = document.createElement('div');
  mask.className = 'tw-cc-mask';
  mask.style.setProperty('--tw-cc-accent', o.accent);
  mask.innerHTML = `
    <div class="tw-cc" role="dialog" aria-modal="true" aria-label="确认扣费">
      <div class="tw-cc-head">确认扣费<button class="tw-cc-x" type="button" aria-label="关闭">×</button></div>
      <div class="tw-cc-body">
        <p class="tw-cc-lead">「${esc(o.action)}」将消耗 <b>${o.cost}</b> 积分</p>
        ${o.highlight ? `<div class="tw-cc-highlight"><span>ZIP</span><p>${esc(o.highlight)}</p></div>` : ''}
        <div class="tw-cc-rows">
          <div><span>当前余额</span><b>${o.balance}</b></div>
          <div><span>扣除后</span><b class="${enough ? '' : 'neg'}">${enough ? o.balance - o.cost : '余额不足'}</b></div>
        </div>
        ${o.note ? `<p class="tw-cc-note">${esc(o.note)}</p>` : ''}
        <div class="tw-cc-actions">
          <button type="button" class="cancel">取消</button>
          <button type="button" class="ok">${enough ? `确认，扣 ${o.cost} 积分` : '去充值'}</button>
        </div>
      </div>
    </div>`;
  document.body.append(mask);

  const close = () => {
    mask.remove();
    document.removeEventListener('keydown', onKey);
  };
  const onKey = (e: KeyboardEvent) => { if (e.key === 'Escape') close(); };
  document.addEventListener('keydown', onKey);
  mask.addEventListener('click', (e) => { if (e.target === mask) close(); });
  mask.querySelector<HTMLButtonElement>('.tw-cc-x')!.onclick = close;
  mask.querySelector<HTMLButtonElement>('.cancel')!.onclick = close;
  const ok = mask.querySelector<HTMLButtonElement>('.ok')!;
  ok.onclick = () => {
    close();
    if (enough) o.onConfirm();
    else o.onTopup();
  };
  ok.focus();
}
