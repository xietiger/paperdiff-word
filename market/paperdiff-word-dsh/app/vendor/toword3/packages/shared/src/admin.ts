/**
 * 管理员数据看板（网页 #/admin ↔ 服务端 /api/admin/stats）共用的类型。
 *
 * 只有 ADMIN_USER_IDS 里的账号拿得到；其余人（含未登录）一律 404，看起来就是没有这个接口。
 * 统计口径默认排除管理员自己和本地调试账号（dev_ 开头），免得自己测试的数据混进来。
 */

/** 按「北京时间的日期」汇总的一天 */
export interface AdminDaily {
  /** YYYY-MM-DD（北京时间） */
  date: string;
  newUsers: number;
  /** 当天用过付费功能的人数（去重） */
  users: number;
  /** 当天付费功能的使用次数 */
  uses: number;
  /** 当天消耗的积分 */
  credits: number;
  paidOrders: number;
  payers: number;
  revenueFen: number;
}

/** 一段时间（今天 / 近 7 天 / 近 30 天）的合计 */
export interface AdminPeriod {
  newUsers: number;
  /** 这段时间里登录或使用过的人（按最近活跃时间算） */
  active: number;
  users: number;
  uses: number;
  payers: number;
  revenueFen: number;
}

export interface AdminFeature {
  /**
   * 这一行的名字。10/22 起按工具汇总（见 credits.ts 的 TOOLS），这里直接是工具名（「一键排版」）。
   * 前端照旧 ACTION_LABEL[action] ?? action：查不到就原样显示，所以已经上线的旧版管理小程序不用改也显示对
   */
  action: string;
  uses: number;
  users: number;
  credits: number;
}

export interface AdminUserRow {
  id: string;
  nickname: string | null;
  status: string;
  createdAt: number;
  lastSeenAt: number | null;
  balance: number;
  /** 登录方式 / 入口：手机号、小程序、网页微信 */
  sources: string[];
  /** 统计窗口内的使用次数 */
  uses: number;
  /** 累计充值（分） */
  paidFen: number;
}

/** 今天按消耗积分从高到低的一位用户。uses 是今天的次数，不是统计窗口 */
export interface AdminCreditRank {
  id: string;
  nickname: string | null;
  status: string;
  createdAt: number;
  lastSeenAt: number | null;
  balance: number;
  sources: string[];
  /** 今天消耗的积分 */
  credits: number;
  /** 今天用付费功能的次数 */
  uses: number;
  paidFen: number;
}

export interface AdminStats {
  generatedAt: number;
  /** 每日明细覆盖的天数 */
  days: number;
  /** 被排除在统计之外的账号数（管理员 + 调试账号） */
  excluded: number;
  totals: {
    /** 注册过的用户（含已注销） */
    users: number;
    deleted: number;
    banned: number;
    /** 按登录方式 / 入口（一个人可以同时算进几类） */
    phone: number;
    miniProgram: number;
    webWechat: number;
    /** 累计付过钱的人数 */
    payers: number;
    paidOrders: number;
    revenueFen: number;
    /** 按支付通道拆开的收入（分）：vpay / wxpay = 小程序，native = 网页，mock = 模拟支付 */
    revenueByChannel: Record<string, number>;
    /** 所有用户手里还没花掉的积分 */
    outstandingCredits: number;
  };
  today: AdminPeriod;
  last7: AdminPeriod;
  last30: AdminPeriod;
  /** 旧 → 新 */
  daily: AdminDaily[];
  /** 统计窗口内各功能的使用情况，按次数从多到少 */
  features: AdminFeature[];
  /** 最新注册的用户 */
  newest: AdminUserRow[];
  /**
   * 今天（北京时间）按消耗积分从高到低，最多 10 人。
   * 今天实际消耗过积分的人数见 todaySpenders；名单只截前 10。
   */
  todayRanking: AdminCreditRank[];
  /** 今天消耗过积分的人数（去重，不受 10 人上限影响） */
  todaySpenders: number;
}

/** 北京时间的日期串 YYYY-MM-DD —— 服务端、前端都按这个口径分天 */
export function bjDate(ms: number): string {
  return new Date(ms + 8 * 3600_000).toISOString().slice(0, 10);
}
