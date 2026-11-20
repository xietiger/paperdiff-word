/**
 * 意见反馈：用户在主站 #/feedback 提交文字 + 截图，管理员在 #/admin/feedback 按天查看、
 * 给提交人返还积分，也能给任意账号加积分。前后端共用这里的上限与数据结构。
 */

export const FEEDBACK = {
  /** 文字至少几个字：防误点提交空反馈 */
  MIN_TEXT: 5,
  MAX_TEXT: 500,
  MAX_IMAGES: 4,
  /** 单张截图解码后的上限。前端先压到长边 MAX_SIDE 的 JPEG，一般只有一两百 KB，这里只是兜底 */
  MAX_IMAGE_BYTES: 1.5 * 1024 * 1024,
  MAX_SIDE: 1600,
  /** 每人每天最多提交几条 */
  PER_DAY: 5,
} as const;

/**
 * 反馈话题（可选）。用户先挑一个，输入框的提示跟着换成「这类问题写什么最有用」；
 * 后台每条反馈上显示成标签，扣费疑问一眼能挑出来。
 */
export const FEEDBACK_TOPICS = {
  bug: '遇到问题',
  billing: '扣费疑问',
  idea: '功能建议',
  other: '其他',
} as const;
export type FeedbackTopic = keyof typeof FEEDBACK_TOPICS;
export const isFeedbackTopic = (v: unknown): v is FeedbackTopic =>
  typeof v === 'string' && Object.prototype.hasOwnProperty.call(FEEDBACK_TOPICS, v);

/** 后台按天看反馈，一页多少条 */
export const ADMIN_FEEDBACK_PAGE_SIZE = 30;

/** 管理员给任意账号加积分的单次上限 */
export const ADMIN_GRANT_MAX = 100_000;
/** 给反馈提交人返还积分的上限（一条反馈只返一次）。要补更多就走「加积分」 */
export const FEEDBACK_REFUND_MAX = 1_000;

/** 反馈提交前后最近的扣费：管理员返还时一眼看出该返多少 */
export interface AdminFeedbackCharge {
  delta: number;
  /** 扣费动作（ACTION_LABEL 的键，如 'fmt.docx'） */
  action: string;
  createdAt: number;
}

export interface AdminFeedbackItem {
  id: string;
  userId: string;
  nickname: string | null;
  /** active / banned / deleted */
  status: string;
  balance: number;
  /** 用户挑的话题，没挑是 null */
  topic: FeedbackTopic | null;
  content: string;
  /** 截图 id，按 /api/admin/feedback/image/<id> 取图 */
  images: string[];
  createdAt: number;
  /** 已返还的积分，0 = 还没返 */
  refunded: number;
  refundedAt: number | null;
  charges: AdminFeedbackCharge[];
}

export interface AdminFeedbackDay {
  /** 北京时间 YYYY-MM-DD */
  date: string;
  count: number;
  /** 当天已返还过积分的条数 */
  refunded: number;
}

export interface AdminFeedbackList {
  date: string;
  /** 近 90 天里有反馈的日子，新的在前 */
  days: AdminFeedbackDay[];
  /** 这一天一共多少条、其中返还过的多少条（不只是本页） */
  total: number;
  refunded: number;
  /** 当前第几页（从 1 起）、共几页；每页 ADMIN_FEEDBACK_PAGE_SIZE 条，新的在前 */
  page: number;
  pages: number;
  items: AdminFeedbackItem[];
}

export interface AdminUserBrief {
  id: string;
  nickname: string | null;
  status: string;
  balance: number;
  createdAt: number;
}
