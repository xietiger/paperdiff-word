/**
 * 账号体系的共用契约 —— 前端倒计时、后端签发与校验读的是同一组常量。
 * 任何一个数字都不许在前端或后端各写一份。
 */

/**
 * 身份提供方。一个用户可以同时绑定多个，至少要留一个。
 *
 * 2026-09-24 起去掉了邮箱登录：库里 identities 表可能还留着 provider='email' 的老记录，
 * 但它们不再能登录，服务端列身份时也会过滤掉（见 server/src/users.ts 的 LOGIN_PROVIDERS）。
 */
export type IdentityProvider = 'phone' | 'wechat';

export const IDENTITY_LABEL: Record<IdentityProvider, string> = {
  phone: '手机号',
  wechat: '微信',
};

/** 能收验证码的身份：只有手机号（走短信，见 server/src/sms.ts）。 */
export type CodeChannel = 'phone';

/** 账号状态。banned 的用户仍能登录接口，但所有需要身份的请求直接 403。 */
export type UserStatus = 'active' | 'banned';

/** 验证码用途。分开是为了让「登录码」不能拿去换绑手机号。 */
export type CodePurpose = 'login' | 'bind';

export const VERIFY = {
  /** 验证码位数 */
  CODE_LENGTH: 6,
  /** 有效期（秒） */
  TTL_SECONDS: 5 * 60,
  /** 重发冷却（秒）—— 前端倒计时读的就是它 */
  RESEND_COOLDOWN_SECONDS: 60,
  /** 同一码最多验几次，超了直接作废，防在线爆破 */
  MAX_ATTEMPTS: 5,
  /** 同一手机号每天最多发多少条 */
  MAX_PER_PHONE_PER_DAY: 10,
  /** 同一 IP 每天最多发多少条 */
  MAX_PER_IP_PER_DAY: 30,
  /** 同一手机号 + IP 的登录尝试上限（每 10 分钟） */
  MAX_LOGIN_ATTEMPTS: 10,
  LOGIN_ATTEMPT_WINDOW_SECONDS: 10 * 60,
} as const;

/**
 * 个人资料的边界。前后端读同一组 —— 网页的 prompt 提示、小程序的 maxlength、
 * 服务端的校验都在用，任何一处写死都会出现「填得进去、存不下来」。
 */
export const PROFILE = {
  /**
   * 昵称长度。
   *
   * 上限不看产品口味，看微信：`input type="nickname"` 一键填进来的就是微信昵称，
   * 而微信昵称最长 32 个字符。卡在 20 会让这部分用户点完「使用微信昵称」直接保存失败。
   */
  NICKNAME_MAX: 32,
} as const;

/** 中国大陆手机号：1 开头、第二位 3-9、共 11 位。 */
const PHONE_RE = /^1[3-9]\d{9}$/;

/**
 * 规范化手机号：去掉空格、连字符与 +86 / 0086 前缀。
 * 入库前一律走这里，避免同一个号码因为写法不同产生两份身份。
 */
export function normalizePhone(raw: string): string | null {
  const s = raw.replace(/[\s-]/g, '').replace(/^(\+?86|0086)/, '');
  return PHONE_RE.test(s) ? s : null;
}

export const isPhone = (raw: string): boolean => normalizePhone(raw) !== null;

/** 展示用：138****8000 */
export function maskPhone(phone: string): string {
  return PHONE_RE.test(phone) ? `${phone.slice(0, 3)}****${phone.slice(7)}` : phone;
}
