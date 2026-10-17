// verify-multicopy.mjs —— 回归用例：检测 DSH 核心包"多副本双实例"故障
//
// 用途：DSH 升级 / profile junction 重建之后跑一次，确认
//   1) 关键插件解析到的 dsh-scope 是否为同一物理副本（不同 → 双实例）
//   2) 跨副本 scope 是否互通（不通 → agent-presets 会抛 unscoped context）
//   3) dsh-tools 的导出符号 TOOL_RUNTIME_SCHEDULER 是否跨副本同一
//
// 用法：node verify-multicopy.mjs
// 退出码：0 = 全通过；1 = 存在双实例问题
import { createRequire } from 'node:module';
import { pathToFileURL } from 'node:url';

const ROOT = (process.env.DSH_TOOLS_ROOT ||
  'C:\\Users\\张谦\\.dsh\\tools\\dsh\\node_modules\\@deepseek-ai\\').replace(/\\+$/, '\\');

// 关键插件入口（可按本机布局调整）
const ENTRIES = {
  'dsh-agent-presets': ROOT + 'dsh\\node_modules\\@deepseek-ai\\dsh-agent-presets\\lib\\index.js',
  'dsh-agent-loop': ROOT + 'dsh-base\\node_modules\\@deepseek-ai\\dsh-agent-loop\\lib\\index.js',
  'dsh-agent': ROOT + 'dsh-base\\node_modules\\@deepseek-ai\\dsh-agent\\lib\\index.js',
  'dsh-tool-cordis': ROOT + 'dsh\\node_modules\\@deepseek-ai\\dsh-tool-cordis\\lib\\index.js',
};

let pass = 0, fail = 0;
const chk = (ok, msg) => { console.log((ok ? 'PASS  ' : 'FAIL  ') + msg); ok ? pass++ : fail++; };

// ---- 1) dsh-scope 解析路径是否唯一 ----
const scopePaths = new Map();
for (const [name, entry] of Object.entries(ENTRIES)) {
  try {
    const p = createRequire(entry).resolve('@deepseek-ai/dsh-scope');
    if (!scopePaths.has(p)) scopePaths.set(p, []);
    scopePaths.get(p).push(name);
  } catch (e) { console.log('  (跳过 ' + name + ': ' + e.code + ')'); }
}
console.log('=== dsh-scope 解析副本数: ' + scopePaths.size + ' ===');
for (const [p, who] of scopePaths) console.log('  ' + p.replace(ROOT, '') + '  <- ' + who.join(', '));
// 注意：副本数本身不是判据 —— 打了 Symbol.for 补丁后，多副本也能互通。
// 真正的判据是下面的"跨副本语义互通"，故此处仅作提示。
console.log('  （多副本本身无害；判据见下方跨副本互通检查）');

// ---- 2) 跨副本 scope 语义互通（有 2 个以上副本时必须验证） ----
const paths = [...scopePaths.keys()];
if (paths.length >= 2) {
  const A = await import(pathToFileURL(paths[0]).href);
  const B = await import(pathToFileURL(paths[1]).href);
  const ctx = { plugin: () => ({ ctx: { extend: (x) => Object.assign(Object.create(null), x) } }) };
  const K = { id: 'k' }, P = { id: 'p' };
  const seen = A.scopeOf(B.createScope(ctx, K).ctx);
  chk(seen === K, 'scopeOf(createScope) 跨副本可读（未打补丁时应为 undefined）');
  B.bindScopeParent(K, P);
  chk(A.scopeParentOf(K) === P, 'scopeParents 跨副本共享');
} else {
  chk(true, '仅一个 dsh-scope 副本，无跨副本风险');
}

// ---- 3) dsh-tools 导出符号跨副本同一 ----
const TA = ROOT + 'dsh\\node_modules\\@deepseek-ai\\dsh-tools\\lib\\index.js';
const TB = ROOT + 'dsh-base\\node_modules\\@deepseek-ai\\dsh-tools\\lib\\index.js';
try {
  const a = await import(pathToFileURL(TA).href);
  const b = await import(pathToFileURL(TB).href);
  const reg = {};
  reg[a.TOOL_RUNTIME_SCHEDULER] = 1;
  chk(reg[b.TOOL_RUNTIME_SCHEDULER] === 1, 'TOOL_RUNTIME_SCHEDULER 跨副本同一（已用 Symbol.for）');
} catch (e) { chk(false, 'dsh-tools 符号检查失败: ' + e.message); }

console.log('\n合计 ' + (pass + fail) + ' 项，PASS ' + pass + ' / FAIL ' + fail);
console.log(fail === 0 ? '判定：无多副本双实例问题' : '判定：存在多副本双实例问题（见 fail 项）');
process.exit(fail === 0 ? 0 : 1);
