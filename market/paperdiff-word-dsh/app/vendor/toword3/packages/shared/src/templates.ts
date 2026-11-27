/**
 * 公共模板库：用户把自己上传的期刊 / 学校模板里的**排版参数**贡献出来，管理员审核后
 * 所有人在「一键排版」里先搜库、搜不到再上传自己的模板。
 *
 * 隐私红线（与 web/portal/legal.html、小程序隐私政策里写的完全一致）：
 *   - 模板文件不落库，提完即丢；
 *   - 进库的只有排版参数（字体、字号、行距、页边距这类），以及审核摘要（认出了几类段落、
 *     哪些项来自批注、有几处示范与批注对不上），**不含正文、文件名、批注原文**；
 *   - 只有用户主动勾选才提交；管理员审核通过后才对其他人可见；贡献者随时可以要求下架。
 *
 * 参数一律由服务端提取（客户端只带回一张一次性的票据，见 server/src/routes/templates.ts），
 * 所以别人拿不到「伪造一套参数上架」的口子。
 */
import type { LayoutGroup, LayoutProfile, TemplateSource } from './layout.ts';

/** 一条模板在库里的状态。pending → published / rejected；published → offline（下架） */
export type TemplateStatus = 'pending' | 'published' | 'rejected' | 'offline';

export const TEMPLATE_STATUSES: TemplateStatus[] = ['pending', 'published', 'rejected', 'offline'];

export const TEMPLATE_STATUS_LABEL: Record<TemplateStatus, string> = {
  pending: '待审核',
  published: '已上架',
  rejected: '已驳回',
  offline: '已下架',
};

/** 公开名称与说明的长度上限（弹窗里的输入框、服务端都按这个截） */
export const TEMPLATE_NAME_MAX = 40;
export const TEMPLATE_DESC_MAX = 80;
/** 名称里出现这些就别提交：模板文件名里常常带着姓名、学号，会连同名称一起公开 */
export const TEMPLATE_NAME_BAD_RE = /\d{6,}|学号|手机号|身份证|电话|邮箱/;

/** 每人每天最多贡献几条；一次提取的结果最多能用这么久（2 小时）来提交贡献 */
export const TEMPLATE_CONTRIBUTE_PER_DAY = 5;
export const TEMPLATE_TICKET_TTL_MS = 2 * 3600 * 1000;
/** 搜库一次最多回多少条 */
export const LIBRARY_SEARCH_MAX = 50;
/** 后台一页多少条 */
export const ADMIN_TEMPLATE_PAGE_SIZE = 20;

/**
 * 审核摘要：TemplateReport（packages/layout/src/template.ts）的脱敏子集。
 * 刻意丢掉 fileName（可能是「张三毕业论文模板」）和 notes（里面引用了批注原文），
 * 只留「认出了几类段落、每类认了几段、哪些项来自批注、哪几项对不上」。
 */
export interface TemplateReview {
  /** 模板里一共几条批注 */
  comments: number;
  /** 用上了几条批注 / 说明里的格式要求 */
  usedSpecs: number;
  page: TemplateSource;
  table: TemplateSource;
  roles: {
    role: string;
    samples: number;
    from: Record<string, TemplateSource>;
    /** 示范段落与批注对不上的地方（只写格式差异，不含批注原文） */
    conflicts: string[];
  }[];
}

/** 库列表里的一条（不含排版参数本身，选中后再取详情） */
export interface LibraryTemplate {
  id: string;
  name: string;
  desc: string;
  group: LayoutGroup;
  /** 认出了几类段落的格式（列表上显示「认出 8 类段落」） */
  roles: number;
  publishedAt: number;
}

export interface LibraryTemplateDetail extends LibraryTemplate {
  profile: LayoutProfile;
}

/** 后台列表里的一条：带上完整参数与脱敏摘要，供管理员核对后再上架 */
export interface AdminTemplateItem {
  id: string;
  name: string;
  desc: string;
  group: LayoutGroup;
  status: TemplateStatus;
  /** 贡献者（只在后台可见） */
  userId: string;
  nickname: string | null;
  createdAt: number;
  reviewedAt: number | null;
  publishedAt: number | null;
  /** 驳回理由 / 上架备注 */
  note: string | null;
  profile: LayoutProfile;
  review: TemplateReview;
}

export interface AdminTemplateList {
  status: TemplateStatus;
  counts: Record<TemplateStatus, number>;
  page: number;
  pages: number;
  total: number;
  items: AdminTemplateItem[];
}
