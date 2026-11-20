/**
 * 积分模型 —— 三端（md 网页 / doc 网页 / 微信小程序）共用的唯一契约。
 * 改这里一处，前后端同时生效；任何一端都不许自己写死数字。
 */

/** 充值汇率：1 元 = 100 积分。金额一律用「分」为单位的整数，杜绝浮点误差。 */
export const CREDITS_PER_YUAN = 100;
export const CREDITS_PER_FEN = CREDITS_PER_YUAN / 100; // 1 分 = 1 积分

/** 计费动作。扣费与幂等都以此为键。 */
export type BillableAction =
  | 'md.word'      // Markdown → 复制到 Word（成品 HTML）
  | 'md.docx'      // Markdown → 导出 .docx
  | 'md.pdf'       // Markdown → 导出 PDF（浏览器打印通道）
  | 'doc.translate' // 论文翻译（小程序与 doc 网页共用）
  | 'ref.crossref' // docx 自动加交叉引用
  | 'fmt.docx'     // docx 一键排版（预览免费，导出才扣）
  | 'lit.review'   // 文献综述生成（检索免费，撰写才扣）
  | 'tex.docx'     // LaTeX 互转：LaTeX → Word（报告、预览免费，导出才扣）
  | 'tex.latex'    // LaTeX 互转：Word → LaTeX、LaTeX 换期刊模板（同上）
  | 'tex.pdf';     // LaTeX 互转：导出 PDF（同价，2026-10-22 起；同格式转换「PDF 和 .docx 同价」的规矩）

/**
 * 每个动作的积分单价。
 *
 * ⚠️ 论文翻译、格式转换、一键排版不是一口价：翻译按字数（translateCost），
 *    格式转换与一键排版按字数 + 独立公式（mdCost / fmtCost）。
 *    这里的 'doc.translate' / 'md.word' / 'md.docx' / 'md.pdf' / 'fmt.docx' 只是它们的**起步价**（= 最低收费），
 *    给展示文案用；真正扣多少一律走那两个函数。
 */
export const ACTION_COST: Record<BillableAction, number> = {
  'md.word': 20,       // 起步价；实际按字数 + 独立公式计，见 mdCost()
  'md.docx': 20,       // 同上
  'md.pdf': 20,        // 同上（2026-10-14 起和导出 .docx 一样按字数 + 独立公式计；9/24–10/13 是一口价 20，再之前免费）
  'doc.translate': 50,  // 起步价；实际按字数计，见 translateCost()
  'ref.crossref': 100,  // 1 元/篇（纯服务端计算，无外部成本）。10/7 试过按字数计，当天改回一口价
  'fmt.docx': 20,       // 起步价；实际按字数 + 独立公式计，见 fmtCost()
  'lit.review': 300,    // 3 元/篇（9/24 从 1000 调到 600，9/28 再降到 300；有 LLM 与检索 API 成本，且产出是一整章）
  'tex.docx': 20,       // 起步价；实际按字数计，见 texCost()（2026-10-21 用户定：同一键排版）
  'tex.latex': 20,      // 同上，两个方向一个价
  'tex.pdf': 20,        // 同上，导出 PDF 和导出 Word / LaTeX 一个价
};

/**
 * 论文翻译按字数计价（2026-09-24 起，取代「300 积分 / 篇」）。
 *
 * 为什么按字数：翻译的成本是大模型按文字量收的钱，一口价下短文档用户觉得贵、
 * 整本学位论文又亏本。按字数两头都对得上。
 *
 * 规则：每千字 perThousand 积分，**按实际字数折算、向上取整到 1 积分**，不足 min 按 min 收。
 *   12,345 字 → ceil(12345 × 50 / 1000) = 618 积分（不是按 13 千字收 650）
 *     300 字 → ceil(15) = 15 → 不足 50，收 50
 *
 * 「字数」由翻译服务数（translate/app/services/wordcount.py），口径与 Word 的字数统计一致：
 * 中文按字、英文与数字按词；只数真正要翻译的段落，公式、图片、纯英文段落不算。
 * 数字数免费 —— 上传后先看到字数和价格，满意再付。
 */
export const TRANSLATE_PRICING = {
  /** 每千字多少积分 */
  perThousand: 50,
  /** 最低收费 */
  min: 50,
} as const;

/** 按字数算翻译价格。前端报价、服务端扣费都调这一个函数，两边不可能算出不同的数。 */
export function translateCost(words: number): number {
  const n = Math.max(0, Math.floor(words));
  return Math.max(TRANSLATE_PRICING.min, Math.ceil((n * TRANSLATE_PRICING.perThousand) / 1000));
}

/**
 * 格式转换（复制到 Word / 导出 .docx）按内容计价（2026-09-24 起，取代「50 积分 / 次」）。
 *
 *   价格 = 每千字 perThousand（按实际字数折算、向上取整） + 每个独立公式 perDisplayFormula，
 *          合计不足 min 按 min 收。
 *
 * 「独立公式」= 单独成行的 $$…$$ / \[…\]（渲染器里的 displayMath）。**行内公式不收费** ——
 * 正文里「设 $x$ 为…」这种小符号不该按公式算钱；嵌在文字中间的 $$…$$ 渲染成行内，也不算。
 * 转换 Word 原生公式的价值主要在独立公式（多行推导、矩阵、编号），所以只给它加权。
 *
 * 字数口径与论文翻译一致（countWords）：中文按字（不含标点），英文与数字按词；公式里的 LaTeX 不算字。
 * 复制、导出仍是每次单独计费。计数在服务端做（packages/render 的 measureMarkdown），
 * 报价、复制、导出三处用同一个函数，数出来的一定是同一个数。
 *
 *   普通回答 800 字、无独立公式       → 16 → 最低 20
 *   2,000 字、6 个独立公式、40 个行内 → 40 + 120 = 160
 *   只转 1 个独立公式（没什么正文）     → 20
 *
 * 2026-09-24 独立公式从 10 调到 20：很多人专门拿它单独转公式。一键排版的公式 9/28 起不收费。
 * 2026-09-28 每千字与最低收费都从 50 降到 30（独立公式不变）。
 * 2026-10-12 每千字与最低收费再从 30 降到 20（独立公式仍 20）。
 */
/**
 * 格式转换一次能处理多大的原文（UTF-8 字节）。上传文件的前端检查和服务端渲染接口用同一个数 ——
 * 以前前端放 2 MB、服务端只收 300 KB，一本 0.9 MB 的书能上传却怎么都转不出来（2026-10-13）。
 * 2 MB 大约 60 万汉字；本机实测 0.9 MB、26 万字的书渲染不到 0.1 秒。
 */
export const MD_MAX_BYTES = 2 * 1024 * 1024;

export const MD_PRICING = {
  /** 每千字多少积分 */
  perThousand: 20,
  /** 每个独立公式多少积分（行内公式不收） */
  perDisplayFormula: 20,
  /** 最低收费 */
  min: 20,
} as const;

/** 按内容计价的规则形状：格式转换与一键排版共用（数值各自一份：独立公式 md 20、fmt 0） */
export interface ContentPricing {
  perThousand: number;
  perDisplayFormula: number;
  min: number;
}

/** 每千字 perThousand（按实际字数折算、向上取整）+ 每个独立公式 perDisplayFormula，不足 min 按 min */
export function contentCost(
  pricing: ContentPricing,
  m: { words: number; displayFormulas: number },
): number {
  const words = Math.max(0, Math.floor(m.words));
  const formulas = Math.max(0, Math.floor(m.displayFormulas));
  const cost = Math.ceil((words * pricing.perThousand) / 1000) + formulas * pricing.perDisplayFormula;
  return Math.max(pricing.min, cost);
}

export const mdCost = (m: { words: number; displayFormulas: number }): number => contentCost(MD_PRICING, m);

/**
 * 一键排版（导出 .docx）按内容计价（2026-09-24 起，取代「150 积分 / 次」）：
 * 每千字 20，最低 20，公式不另收费（10/12 前是每千字 30、最低 30；9/28 前是每千字 50 + 每个独立公式 10、最低 50）。
 * perDisplayFormula 留着写 0 而不是删掉：计价形状与格式转换共用，接口也照旧下发这个字段。
 *
 * 字数与公式数在上传识别（/api/fmt/analyze）时就数好，计数函数是 layout.ts 的 measureLayout()：
 * 前端拿它显示价格，服务端拿它扣费，同一个函数，同一份文档模型。
 * 换模板、改段落类型不改变内容，所以同一份文档怎么调样式都是同一个价。
 */
export const FMT_PRICING: ContentPricing = {
  perThousand: 20,
  perDisplayFormula: 0,
  min: 20,
};

export const fmtCost = (m: { words: number; displayFormulas: number }): number => contentCost(FMT_PRICING, m);

/**
 * LaTeX 互转（两个方向一个价，2026-10-21 用户定：和一键排版同价）：每千字 20，最低 20，公式不另收费。
 * 字数在上传解析时就数好（packages/tex 的 summarize，同一个 countWords）；换模板、换样式不改变价格。
 */
export const TEX_PRICING: ContentPricing = { ...FMT_PRICING };

export const texCost = (words: number): number => contentCost(TEX_PRICING, { words, displayFormulas: 0 });

/**
 * 字数统计 —— 按字数计价的两个工具（论文翻译、格式转换）共用同一个口径。
 * 与翻译服务（Python，translate/app/services/wordcount.py）写法一一对应，改一边要改另一边：
 *   中文：中日韩统一表意文字每个算 1 字（基本区 + 扩展 A + 兼容区；标点不在这些区里，天然不计）
 *   英文 / 数字：连续的字母数字算 1 词，连字符、撇号、小数点连着的算同一个词（state-of-the-art、3.14）
 */
const CJK_RE = /[\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff]/g;
const WORD_RE = /[A-Za-z0-9]+(?:['’.\-][A-Za-z0-9]+)*/g;

export function countWords(text: string): number {
  if (!text) return 0;
  const cjk = text.match(CJK_RE)?.length ?? 0;
  const words = text.replace(CJK_RE, ' ').match(WORD_RE)?.length ?? 0;
  return cjk + words;
}

/**
 * 改版前「一篇 300 积分」的旧价。
 *
 * 只给**还没升级的老版本小程序**用：它的确认弹窗上写的是 300，用户点确认时同意的就是 300，
 * 服务端按它扣才不会出现「说好 300、实际扣了 618」。新版小程序发布、老版本没人用了就可以删。
 */
export const LEGACY_TRANSLATE_COST = 300;

export const ACTION_LABEL: Record<BillableAction, string> = {
  'md.word': '复制到 Word',
  'md.docx': '导出 .docx',
  'md.pdf': '导出 PDF',
  'doc.translate': '论文翻译',
  'ref.crossref': '添加交叉引用',
  'fmt.docx': '一键排版',
  'lit.review': '文献综述生成',
  'tex.docx': 'LaTeX 转 Word',
  'tex.latex': 'Word 转 LaTeX',
  'tex.pdf': 'LaTeX 互转导出 PDF',
};

/**
 * 六个工具各管哪些计费动作（顺序同主站工具箱）。管理端「各功能使用」按工具汇总，不按动作列：
 * 格式转换的复制 / .docx / PDF、LaTeX 互转的三种导出都并成一行；不属于这六个工具的扣费不列。
 */
export const TOOLS: { id: string; label: string; actions: BillableAction[] }[] = [
  { id: 'fmt', label: '一键排版', actions: ['fmt.docx'] },
  { id: 'md', label: '格式转换', actions: ['md.word', 'md.docx', 'md.pdf'] },
  { id: 'doc', label: '论文翻译', actions: ['doc.translate'] },
  { id: 'lit', label: '文献综述', actions: ['lit.review'] },
  { id: 'ref', label: '交叉引用', actions: ['ref.crossref'] },
  { id: 'tex', label: 'LaTeX 互转', actions: ['tex.docx', 'tex.latex', 'tex.pdf'] },
];

/**
 * 免重复计费窗口的时长。**目前没有任何动作用它**（见下面的 BILLING_GROUP），留着是为了
 * 哪天想恢复「同一篇文档一段时间内只算一次钱」时，改 BILLING_GROUP 一处就够。
 */
export const REBILL_WINDOW_HOURS = 24;

/**
 * 哪些动作进「同一篇文档 REBILL_WINDOW_HOURS 小时内只算一次钱」的免重复窗口。
 *
 * **2026-09-23 起清空：每次导出 / 复制 / 翻译 / 生成都独立扣费。** 前端在每次扣分前
 * 都会弹窗确认（「确认扣费」），用户点了确认才扣。
 *
 * 想恢复窗口，往表里加回动作 → 分组即可，例如 `'md.word': 'md', 'md.docx': 'md'`
 * （同组的动作共享一次扣费）。服务端 consume() / quote() 的窗口逻辑都还在。
 */
export const BILLING_GROUP: Partial<Record<BillableAction, string>> = {};

/** 新用户注册即赠送的积分（让他能完整走通一次，否则不知道好在哪）。 */
export const SIGNUP_BONUS = 500;

/**
 * 邀请好友：被邀请人用邀请链接注册成功，邀请人得 REFERRAL_BONUS 积分（被邀请人照常拿注册赠送，不另加）。
 * 每人每个自然月（北京时间）最多奖励 REFERRAL_MONTHLY_CAP 人，超出的照样记邀请关系但不发积分 ——
 * 一个手机号就能注册一个号，不封顶的话接码平台刷号就是刷钱。
 */
export const REFERRAL_BONUS = 100;
export const REFERRAL_MONTHLY_CAP = 20;

/** 充值套餐。amountFen 是实付金额（分），credits 是到账积分。 */
export interface TopupPlan {
  code: string;
  title: string;
  amountFen: number;
  credits: number;
  bonus: number;
  hint?: string;
}

/**
 * ⚠️ 小程序走虚拟支付：每一档都得先在公众平台「虚拟支付 → 道具配置」建一个同价道具，
 *    再把 ID 填进服务端 VP_PRODUCT_IDS。没配道具的档位 /api/pay/plans 不下发，小程序里看不到。
 */
/** 没有赠送的档位写「约 N 篇排版」：按一键排版每千字单价折算，改价时跟着变 */
function fmtCountHint(credits: number): string {
  return `约 ${Math.floor(credits / FMT_PRICING.perThousand)} 篇排版`;
}

export const TOPUP_PLANS: TopupPlan[] = [
  { code: 'p2',   title: '2 元',   amountFen: 200,   credits: 200,   bonus: 0,    hint: fmtCountHint(200) },
  { code: 'p5',   title: '5 元',   amountFen: 500,   credits: 500,   bonus: 0,    hint: fmtCountHint(500) },
  { code: 'p10',  title: '10 元',  amountFen: 1000,  credits: 1000,  bonus: 0,    hint: fmtCountHint(1000) },
  { code: 'p30',  title: '30 元',  amountFen: 3000,  credits: 3000,  bonus: 200,  hint: '多送 200 积分' },
  { code: 'p100', title: '100 元', amountFen: 10000, credits: 10000, bonus: 1500, hint: '多送 1500 积分' },
];

export function planByCode(code: string): TopupPlan | undefined {
  return TOPUP_PLANS.find((p) => p.code === code);
}

/**
 * 网页端自定义金额：整元、1–2000 元，按 1 元 = 100 积分，不送积分。
 * 只有网页微信支付（APIv3 Native）能收任意金额；小程序虚拟支付每个价位都得先在后台建道具，做不了。
 *
 * 档位代号写成 custom-<元>（如 custom-50）：下单、订单 plan_code、登录回跳的 ?topup= 全都沿用
 * 「一个代号认一档」的老路子，服务端 planFromCode 解析时再校验一遍范围。
 */
export const CUSTOM_TOPUP = { prefix: 'custom-', minYuan: 1, maxYuan: 2000 } as const;

export function customPlan(yuanAmount: number): TopupPlan | undefined {
  if (!Number.isInteger(yuanAmount) || yuanAmount < CUSTOM_TOPUP.minYuan || yuanAmount > CUSTOM_TOPUP.maxYuan) {
    return undefined;
  }
  return {
    code: `${CUSTOM_TOPUP.prefix}${yuanAmount}`,
    title: `自定义 ${yuanAmount} 元`,
    amountFen: yuanAmount * 100,
    credits: yuanAmount * CREDITS_PER_YUAN,
    bonus: 0,
    hint: '自定义金额',
  };
}

/** 档位代号 → 套餐：固定档位，或 custom-<元> 自定义金额（范围不对返回 undefined） */
export function planFromCode(code: string): TopupPlan | undefined {
  if (code.startsWith(CUSTOM_TOPUP.prefix)) {
    const n = code.slice(CUSTOM_TOPUP.prefix.length);
    return /^\d{1,6}$/.test(n) ? customPlan(Number(n)) : undefined;
  }
  return planByCode(code);
}

/** 该套餐实际到账的总积分。 */
export function totalCredits(plan: TopupPlan): number {
  return plan.credits + plan.bonus;
}

/**
 * iOS 设备充值的到账比例：苹果要抽平台服务费，同样的钱到账积分打七折。
 * 只折充值本金那部分（credits），赠送（bonus）照原数给 —— 赠送本来就不是拿钱换的。
 *
 * 付款设备只能由小程序自己报（wx.getDeviceInfo().platform）—— 虚拟支付查单结果里没有
 * 能确认的平台字段。服务端按上报值算好积分、下单时快照进订单，到账只认订单里的数。
 */
export const IOS_CREDIT_RATE = 0.7;

/**
 * 网页上的提示：网页价目板显示原价积分，但用户要扫码进小程序付款 ——
 * 拿 iPhone 扫进去看到的是七折后的数，不先说一声会以为被坑。
 * 是 HTML（带 <b> 强调），各处都单独放一个醒目的提示框，不混在灰色小字里。
 */
export const IOS_TOPUP_NOTE_HTML =
  `<b>iPhone、iPad 用户请注意：</b>在苹果设备上充值需承担平台服务费，`
  + `<b>充值部分到账积分为所示的 ${Math.round(IOS_CREDIT_RATE * 100)}%</b>（赠送积分保持不变），以小程序充值页显示为准。`;

/**
 * 网页能直接扫码付款之后（APIv3 Native）用这句替换上面那句：网页付款不经过苹果、按所示积分全额到账，
 * 七折只发生在 iPhone、iPad 的小程序里。
 * ⚠️ 只能出现在普通浏览器里 —— 小程序 web-view 里看网页时照旧用 IOS_TOPUP_NOTE_HTML，
 *    在小程序里说「去网页付更划算」就是引导 iOS 用户绕开虚拟支付。
 */
export const WEBPAY_IOS_NOTE_HTML =
  `<b>在网页上用微信扫码付款，按所示积分全额到账。</b>在 iPhone、iPad 的小程序里充值需承担平台服务费，`
  + `充值部分到账积分为所示的 ${Math.round(IOS_CREDIT_RATE * 100)}%（赠送积分保持不变）。`;

/**
 * 没登录点了某一档充值：先去登录，登录页的 from 回跳地址上带 `?topup=<档位>`，
 * 回到原页面后看到它就接着弹这一档的付款码（并把它从地址栏去掉）。主站、格式转换、一键排版共用这个名字。
 */
export const RESUME_TOPUP_PARAM = 'topup';

export type PayPlatform = 'ios' | 'other';

/** 小程序上报的 platform 归一：只有 ios 打折，安卓、鸿蒙、PC 微信、开发者工具、没报的老版本都按原价 */
export const payPlatform = (raw: unknown): PayPlatform => (raw === 'ios' ? 'ios' : 'other');

/**
 * 按付款设备折算后的套餐：只有 credits 打折取整，bonus 不动。
 * 有赠送的档位 hint 是「多送 200 积分」，数没变、照用；没赠送的 hint 是「约 4 篇排版」，
 * 写的是原价篇数，得按折后积分重算。
 */
export function planForPlatform(plan: TopupPlan, platform: PayPlatform): TopupPlan {
  if (platform !== 'ios') return plan;
  const credits = Math.floor(plan.credits * IOS_CREDIT_RATE);
  return {
    ...plan,
    credits,
    // 和原价文案同一个口径：按一键排版每千字单价折算篇数
    hint: plan.bonus ? plan.hint : fmtCountHint(credits),
  };
}

export function yuan(fen: number): string {
  return (fen / 100).toFixed(2);
}
