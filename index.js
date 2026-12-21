// 招投标商务助手 · DSH host plugin
// Registers four runtime skills and one read-only deliverable audit tool.
// No dependencies, no network, no absolute paths: the whole folder is portable.

import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { auditPaths, renderAuditText } from './lib/audit.mjs';

const PACKAGE_DIR = path.dirname(fileURLToPath(import.meta.url));

export const inject = ['skills', 'tools'];

const SKILL_DEFS = [
  {
    name: 'bidding-analysis',
    description:
      '招投标文件商务解析主流程（完整升级版，优先于旧版 bidding-commerce）：读全招标文件，抽取前附表资格条件、硬性要求、评分办法、废标红线与编制格式要求，审查合同/合同模板风险，默认交付 Word 详细报告和 Excel 两张清单（投标文件清单与响应要点 / 废标注意事项），并做独立复核与成品自检。适用于拿到招标、询价、采购文件后做投标分析与编制交底。',
    whenToUse:
      '用户提供招标/询价/采购文件并要求解析、梳理资格门槛/废标项/格式要求/合同风险或出投标清单时',
  },
  {
    name: 'bidding-bid-review',
    description:
      '投标文件审查（商务为主）：以招标文件为基准，对投标/响应文件做递交前审查或模拟评标——逐项核对资格、形式与响应性、签章、报价一致性、业绩人员材料、偏差表与格式要求，输出带原文依据的问题清单、风险等级与修改建议（Word 审查报告 + Excel 问题清单）。适用于商务标自查、复核、预审或标书体检。',
    whenToUse:
      '用户提供招标文件和投标/响应文件（或只提供投标文件）要求审查、复核、模拟评标、查漏补缺、递交前检查时',
  },
  {
    name: 'bidding-contract-review',
    description:
      '合同/合同模板商务风险审查：逐维检查合同主体、标的与范围、价款调整、付款结算、工期验收、违约责任、解除、知识产权、保密、争议解决等条款，识别前后矛盾、失衡条款与招标文件不一致，输出风险等级、原文依据、修改建议与澄清/谈判话术。适用于招标文件内附合同、待签合同、采购合同模板。',
    whenToUse:
      '用户提供合同、合同模板或招标文件中的合同条款，要求审查风险、找矛盾、出修改建议或谈判要点时',
  },
  {
    name: 'bidding-deliverable-qa',
    description:
      '招投标交付物成品质量闸门：在定稿前检查 Word/Excel 的内容一致性与版式可读性——跨文件数字/结论一致、自包含、红线是否红色加粗；Word 标题层级/表格列宽/表头重复/行距字号；Excel 列宽/行高/冻结/表头/否决项强调；调用 bidding_assistant_audit 做结构扫描并给出修正与复验记录。适用于生成后的 Word 报告、Excel 清单或任何交付前排版检查。',
    whenToUse:
      '招投标解析报告、投标清单、审查报告、合同风险报告等 Word/Excel 已生成，交付前要查格式、可读性、重点层级、内容一致性或修订后复检时',
  },
];

/** Resolve relative paths against the calling agent's current working directory. */
async function resolvePaths(ctx, paths, exec) {
  let base = process.cwd();
  try {
    const wd = typeof ctx.get === 'function' ? ctx.get('workingDirectory') : null;
    if (wd && typeof wd.ensure === 'function' && exec && exec.agent) {
      const current = await wd.ensure(exec.agent, exec.signal);
      if (typeof current === 'string' && current.length > 0) {
        return paths.map((p) => (path.isAbsolute(p) ? p : path.resolve(current, p)));
      }
    }
  } catch { /* fall back to session metadata and process.cwd() */ }
  try {
    const agent = exec && exec.agent;
    const session = agent && agent.session;
    const candidates = [
      session && session.cwd,
      session && session.header && session.header.cwd,
      session && session.meta && session.meta.cwd,
      agent && agent.cwd,
    ];
    const found = candidates.find((v) => typeof v === 'string' && v.length > 0);
    if (found) base = found;
  } catch { /* keep process.cwd() */ }
  return paths.map((p) => (path.isAbsolute(p) ? p : path.resolve(base, p)));
}

function makeAuditTool(ctx) {
  return {
  name: 'bidding_assistant_audit',
  description:
    '只读的招投标交付物质量闸门：检查 Word (.docx) 与 Excel (.xlsx) 的结构与版式可读性信号。' +
    'Word：标题层级、主字号/行距、加粗与红色加粗覆盖、表格超宽/固定布局/表头重复/表头样式、页边距、页码域、修订标记、残留标记与占位符。' +
    'Excel：列宽 6–42、自动换行行的显式行高、行高不足估算、冻结窗格、表头样式、过小字号、错误值/公式错误、占位与残留。' +
    '返回每个文件的 verdict（pass/warn/fail）、问题清单（severity/code/message）与量化指标。' +
    '这是启发式检查：不能证明事实正确，也不替代逐页目视、事实核对与原文校对。请传绝对路径；生成后、修复后各跑一次。',
  parameters: {
    type: 'object',
    properties: {
      paths: {
        type: 'array',
        minItems: 1,
        maxItems: 24,
        items: { type: 'string' },
        description: '要检查的 .docx / .xlsx 绝对路径列表（推荐），例如 Word 报告、Excel 清单。',
      },
    },
    required: ['paths'],
    additionalProperties: false,
  },
  output: {
    schema: { type: 'object', additionalProperties: true },
    render: (_args, value) => [{ type: 'text', text: renderAuditText(value) }],
  },
  isConcurrencySafe: () => true,
  async execute(args, exec) {
    const paths = await resolvePaths(ctx, args.paths, exec);
    return auditPaths(paths, { signal: exec && exec.signal });
  },
  };
}

/**
 * Cordis host plugin entry.
 * @param {any} ctx
 */
export function apply(ctx) {
  for (const def of SKILL_DEFS) {
    const skillFile = path.join(PACKAGE_DIR, 'skills', def.name, 'SKILL.md');
    const content = fs.readFileSync(skillFile, 'utf8');
    ctx.effect(() => ctx.skills.register({
      name: def.name,
      description: def.description,
      whenToUse: def.whenToUse,
      path: skillFile,
      source: 'bundled',
      provider: 'bidding-assistant',
      invocation: { modelInvocable: true, userInvocable: true },
      resourceBase: { kind: 'directory', path: PACKAGE_DIR },
      content,
    }));
  }
  ctx.effect(() => ctx.tools.register(makeAuditTool(ctx)));
}
