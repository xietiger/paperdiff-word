/**
 * 把一段文本画成二维码（SVG 字符串）。网页端微信支付用：Native 下单拿到的 code_url
 * （形如 weixin://wxpay/bizpayurl?pr=xxx）要自己画成码给用户扫。
 *
 * 在浏览器里画，不走服务端出图：code_url 本身就是下单接口回给前端的，出图多一次往返没有意义。
 * 依赖 qrcode-generator（零依赖、MIT），所以单独一个子路径 `@toword/shared/qr`，
 * 不从 index.ts 导出 —— 服务端用不到它，别让它跟着 index 被拉进去。
 */
import qrcode from 'qrcode-generator';

/** 返回一个自适应容器宽度的 <svg>（scalable），外层用 CSS 定尺寸 */
export function qrSvg(text: string): string {
  // M 级纠错：code_url 很短，M 已经足够扫；H 级码点更密，屏幕小时反而难扫
  const qr = qrcode(0, 'M');
  qr.addData(text);
  qr.make();
  return qr.createSvgTag({ cellSize: 4, margin: 2, scalable: true });
}
