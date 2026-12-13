// tool-c V10 业务逻辑（纯函数 + 状态构造，可在 Node 下测试）：映射、规则、生成、报告、迁移。
(function (root) {
'use strict';

var DEFAULT_CANDIDATES = ['张三', '李四', '王五', '赵六', '王主任', '刘主任', '陈总', '张总', '李总', '周老师', '孙经理', '吴经理', '财务', '市场部', '行政', '人事'];
var SAMPLE_CANDIDATES = ['张三', '李四', '王五', '财务部', '市场部'];
var SAMPLE_TRANSCRIPT = [
'说话人1：大家好，今天开会讨论下半年规划，先请各部门汇报。',
'说话人2：大家好，我是市场部的王五，我先说下市场情况，上半年渠道费用有所上升。',
'说话人3：我是财务部的李四，财务数据方面，上半年收入稳中有升。',
'说话人1：王五，你刚才说的渠道费用再细化一下。',
'说话人2：好的，渠道费用主要包括线上投放和线下活动两部分。',
'旁白：会议暂停十分钟。',
'说话人1：我们继续，下面讨论下半年预算。'
].join('\n');

// 由解析结果构造说话人状态；prev 为旧映射（key -> {mapped, role, enabled, pending}），用于重提后保留
function buildSpeakerState(parsed, prev) {
prev = prev || {};
return parsed.speakers.map(function (sp) {
var p = prev[sp.key] || {};
var mapped = (p.mapped!== undefined)? p.mapped: (sp.preMapped || null);
return {
key: sp.key, display: sp.display, kind: sp.kind, preMapped: sp.preMapped || null,
mapped: mapped, role: p.role || '',
enabled: (p.enabled!== undefined)? p.enabled: (sp.kind!== 'narration'),
pending:!!p.pending,
count: sp.count, chars: sp.chars, order: sp.order
};
});
}

// 规则应用（纯文本替换，非正则，避免注入；返回新文本 + 每条替换数 + 总数）
function applyRulesToText(text, rules) {
var out = text || '';
var perRule = [];
var total = 0;
(rules || []).forEach(function (r) {
if (!r ||!r.find) { perRule.push(0); return;}
var parts = out.split(r.find);
var n = parts.length - 1;
if (n > 0) out = parts.join(r.replace || '');
perRule.push(n);
total += n;
});
return { text: out, perRule: perRule, total: total};
}

// 生成整理结果：每段一行；已映射用映射名，未映射/未选用保留原标签；文头/前言原样；再套规则
function generateResult(segments, speakers, rules) {
var byKey = {};
speakers.forEach(function (s) { byKey[s.key] = s;});
var lines = segments.map(function (seg) {
if (!seg.speakerKey) return seg.text;
var sp = byKey[seg.speakerKey];
var label = seg.speakerDisplay;
if (sp && sp.enabled && sp.mapped) label = sp.mapped;
return label + '：' + seg.text;
});
var base = lines.join('\n');
var applied = applyRulesToText(base, rules);
return { text: applied.text, base: base, ruleStats: applied};
}

// 统计：总字数（去空白？不，原文长度）、非空行数、说话人数、已匹配/待确认/未选用
function computeStats(transcript, speakers) {
var lines = (transcript || '').split(/\r\n|\r|\n/).filter(function (l) { return l.trim().length > 0;});
var matched = 0, pending = 0, unused = 0, unmapped = 0;
speakers.forEach(function (s) {
if (!s.enabled) unused++;
else if (s.mapped) matched++;
else if (s.pending) pending++;
else unmapped++;
});
return {
chars: (transcript || '').length, lines: lines.length, speakerCount: speakers.length,
matched: matched, pending: pending, unused: unused, unmapped: unmapped
};
}

// 匹配报告（TXT）：概要 + 每人明细 + 未匹配清单 + 规则清单
function buildReport(state, generated) {
var st = computeStats(state.transcript, state.speakers);
var totalSegChars = 0;
state.speakers.forEach(function (s) { totalSegChars += s.chars;});
var L = [];
L.push('会议转写说话人匹配报告');
L.push('生成时间：' + new Date().toLocaleString('zh-CN'));
L.push('');
L.push('[概要]');
L.push('原文总字数：' + st.chars + ' 字；非空行数：' + st.lines + ' 行；说话人：' + st.speakerCount + ' 位');
L.push('已匹配：' + st.matched + ' 位；待确认：' + st.pending + ' 位；未匹配：' + st.unmapped + ' 位；未选用：' + st.unused + ' 位');
L.push('批量规则：' + (state.rules || []).length + ' 条；整理后字数：' + (generated? generated.text.length: 0) + ' 字');
L.push('');
L.push('[每人明细]');
state.speakers.forEach(function (s, i) {
var status =!s.enabled? '未选用': (s.mapped? '已匹配→' + s.mapped: (s.pending? '待确认': '未匹配'));
var role = s.role? '（角色：' + s.role + '）': '';
L.push((i + 1) + '. ' + s.display + ' ' + status + role + '；发言 ' + s.count + ' 段，' + s.chars + ' 字');
});
L.push('');
L.push('[未匹配清单]');
var un = state.speakers.filter(function (s) { return s.enabled &&!s.mapped;});
if (!un.length) L.push('无，全部已匹配。');
else un.forEach(function (s) { L.push('- ' + s.display + '：发言 ' + s.count + ' 段，' + s.chars + ' 字' + (s.pending? '（已标记待确认）': ''));});
L.push('');
L.push('[批量规则]');
if (!(state.rules || []).length) L.push('无。');
else state.rules.forEach(function (r, i) { L.push((i + 1) + '. [' + (r.group || '自定义') + '] ' + r.find + ' → ' + r.replace);});
return L.join('\n');
}

// 本次会议人员：roster 非空时只用其中仍在候选池里的人；roster 为空则全部可用（向后兼容）
function activeCandidates(candidates, roster) {
var pool = candidates || [];
var r = (roster || []).filter(function (n) { return pool.indexOf(n) >= 0; });
return r.length ? r : pool.slice();
}

// 规则导入导出（JSON）：导出带版本与时间；导入合并去重（find+replace+group 相同算重复）
function exportRulesJSON(rules) {
return JSON.stringify({ app: 'tool-c', version: 10, exportedAt: new Date().toISOString(), rules: rules || []}, null, 2);
}
function importRulesJSON(text, existing) {
var data;
try { data = JSON.parse(text);} catch (e) { return { error: 'JSON 格式不正确，无法导入。'};}
var incoming = Array.isArray(data)? data: (data.rules || []);
if (!Array.isArray(incoming)) return { error: '文件中没有规则列表。'};
var seen = {};
(existing || []).forEach(function (r) { seen[r.find + '\n' + r.replace + '\n' + (r.group || '')] = 1;});
var added = [], skipped = 0;
incoming.forEach(function (r) {
if (!r || typeof r.find!== 'string' ||!r.find) { skipped++; return;}
var k = r.find + '\n' + (r.replace || '') + '\n' + (r.group || '');
if (seen[k]) { skipped++; return;}
seen[k] = 1;
added.push({ find: r.find, replace: r.replace || '', group: r.group || '自定义'});
});
return { added: added, skipped: skipped};
}

// 旧版 V9 本地存储迁移（键 meeting_speaker_matcher_v9_data）：尽力而为，解析失败返回 null
function migrateOld(raw) {
var obj;
try { obj = JSON.parse(raw);} catch (e) { return null;}
if (!obj || typeof obj!== 'object') return null;
var transcript = obj.transcript || obj.text || obj.rawText || null;
if (!transcript && Array.isArray(obj.blocks) && obj.blocks.length) {
var lines = [];
obj.blocks.forEach(function (b) {
if (!b) return;
var sp = b.speaker || b.speakerId || b.speakerLabel || b.label || '';
var tx = b.text || b.content || b.raw || '';
if (sp && tx) lines.push(sp + '：' + tx);
else if (tx) lines.push(tx);
});
if (lines.length) transcript = lines.join('\n');
}
if (!transcript) return null;
var candidates = obj.candidateNames || obj.candidates || [];
if (!Array.isArray(candidates)) candidates = [];
var rules = obj.rules || [];
if (!Array.isArray(rules)) rules = [];
rules = rules.filter(function (r) { return r && typeof r.find === 'string' && r.find;})
.map(function (r) { return { find: r.find, replace: r.replace || '', group: r.group || '自定义'};});
var mappings = obj.mappings || obj.speakerMap || obj.map || null;
return { transcript: transcript, candidates: candidates, rules: rules, mappings: mappings};
}

var api = {
DEFAULT_CANDIDATES: DEFAULT_CANDIDATES,
SAMPLE_CANDIDATES: SAMPLE_CANDIDATES,
SAMPLE_TRANSCRIPT: SAMPLE_TRANSCRIPT,
buildSpeakerState: buildSpeakerState,
applyRulesToText: applyRulesToText,
generateResult: generateResult,
computeStats: computeStats,
buildReport: buildReport,
activeCandidates: activeCandidates,
exportRulesJSON: exportRulesJSON,
importRulesJSON: importRulesJSON,
migrateOld: migrateOld
};
if (typeof module!== 'undefined' && module.exports) module.exports = api;
else root.ToolCLogic = api;
})(typeof window!== 'undefined'? window: globalThis);
