// tool-c V10 解析核心：说话人提取（宽容识别 + 规范化）与智能推荐线索。
// 浏览器：window.ToolCParse；Node：module.exports（供测试）。
(function (root) {
'use strict';

// 姓名冒号格式的误判黑名单：常见非人名开头的句子，直接当正文续行，不当说话人
var NON_NAME = {
'今天': 1, '明天': 1, '昨天': 1, '注意': 1, '首先': 1, '其次': 1, '另外': 1, '然后': 1,
'但是': 1, '所以': 1, '因为': 1, '如果': 1, '虽然': 1, '尽管': 1, '不过': 1, '而且': 1,
'并且': 1, '或者': 1, '还是': 1, '就是': 1, '比如': 1, '例如': 1, '总之': 1, '综上': 1,
'接下来': 1, '最后': 1, '第一': 1, '第二': 1, '第三': 1, '第四': 1, '第五': 1, '此外': 1,
'同时': 1, '其实': 1, '实际上': 1, '事实上': 1, '目前': 1, '当前': 1, '现在': 1,
'过去': 1, '未来': 1, '刚才': 1, '刚刚': 1, '接着': 1, '随后': 1, '之后': 1, '之前': 1,
'总体': 1, '整体': 1, '具体': 1, '主要': 1, '重点': 1, '关键': 1, '核心': 1,
'会议主题': 1, '会议时间': 1, '会议地点': 1, '参会人员': 1, '参会人': 1, '会议内容': 1,
'会议议题': 1, '会议议程': 1, '议题': 1, '议程': 1, '主题': 1, '地点': 1
};

// 会议文头行（主持人/记录人 + 短内容 = 元数据，如“主持人：张三”，不当说话人，单独成段）
function isMetadataLine(line) {
var s = stripTimestamp(line);
var m = s.match(/^(主持人|记录人)[：:]\s*(.*)$/);
if (m) return m[2].trim().length <= 6;
return false;
}

// 去掉行首时间戳：[00:01:23]、00:01:23、[00:01] 等录音转写常见前缀
function stripTimestamp(line) {
return line.replace(/^\s*(?:\[\d{1,2}:\d{2}(?::\d{2})?\]|\d{1,2}:\d{2}(?::\d{2})?)\s*/, '');
}

// 识别行首说话人标签。返回 {key, display, preMapped, kind, rest}，kind：
// number（说话人N/发言人N/Speaker N，统一归一为说话人N）、name（姓名冒号）、
// bracket（[姓名]）、narration（旁白）。preMapped 非空表示已自带姓名，无需再映射。
// 独立成行的说话人标签（转写稿常见格式：标签一行，正文在下一行；仅限编号标签，避免裸姓名误判）
function matchStandaloneLabel(line) {
var t = stripTimestamp(line).trim();
var m = t.match(/^(?:说话人|发言人|演讲者|Speaker)\s*(\d+)$/i);
if (!m) return null;
return { key: '说话人' + m[1], display: '说话人' + m[1], preMapped: null, kind: 'number' };
}

function matchSpeaker(line) {
var s = stripTimestamp(line);
var m;
m = s.match(/^(旁白|画外音|背景音|画外)[：:]\s*/);
if (m) return { key: '旁白', display: '旁白', preMapped: '旁白', kind: 'narration', rest: s.slice(m[0].length)};
m = s.match(/^(?:说话人|发言人|演讲者|Speaker)\s*(\d+)\s*[：:]\s*/i);
if (m) return { key: '说话人' + m[1], display: '说话人' + m[1], preMapped: null, kind: 'number', rest: s.slice(m[0].length)};
m = s.match(/^[\u3010\[]([\u4e00-\u9fa5]{2,4})[\u3011\]]\s*[：:]?\s*/);
if (m) return { key: '姓名:' + m[1], display: m[1], preMapped: m[1], kind: 'bracket', rest: s.slice(m[0].length)};
m = s.match(/^([\u4e00-\u9fa5]{2,4})[：:]\s*(.+)$/);
if (m && !NON_NAME[m[1]]) {
if ((m[1] === '主持人' || m[1] === '记录人') && m[2].trim().length <= 6) return null;
if (m[1] === '主持人' || m[1] === '记录人') return { key: '姓名:' + m[1], display: m[1], preMapped: null, kind: 'name', rest: m[2] };
return { key: '姓名:' + m[1], display: m[1], preMapped: m[1], kind: 'name', rest: m[2] };
}
return null;
}

// 全文解析：segments（每段 = 一个说话人标签 + 后续正文，续行并入上一段），
// speakers（按首次出现排序），stats（各格式段数 + 续行 + 前言行数）。
function parseTranscript(text) {
var lines = (text || '').split(/\r\n|\r|\n/);
var segments = [];
var map = {};
var stats = { number: 0, name: 0, bracket: 0, narration: 0, continuation: 0, preamble: 0};
var cur = null;
var order = 0;
lines.forEach(function (raw) {
if (!raw.trim()) return; // 空行跳过（段与段的分隔，不产生空段）
var standalone = matchStandaloneLabel(raw);
if (standalone) {
cur = { id: 'seg' + segments.length, speakerKey: standalone.key, speakerDisplay: standalone.display, kind: 'number', text: '', order: order++ };
segments.push(cur);
if (!map[standalone.key]) {
map[standalone.key] = { key: standalone.key, display: standalone.display, preMapped: null, kind: 'number', order: Object.keys(map).length, count: 0, chars: 0 };
}
map[standalone.key].count++;
stats.number++;
} else if (isMetadataLine(raw)) {
cur = { id: 'seg' + segments.length, speakerKey: '', speakerDisplay: '', text: raw, order: order++ };
segments.push(cur);
stats.preamble++;
} else if (matchSpeaker(raw)) {
var sp = matchSpeaker(raw);
cur = { id: 'seg' + segments.length, speakerKey: sp.key, speakerDisplay: sp.display, kind: sp.kind, text: sp.rest || '', order: order++};
segments.push(cur);
if (!map[sp.key]) {
map[sp.key] = { key: sp.key, display: sp.display, preMapped: sp.preMapped, kind: sp.kind, order: Object.keys(map).length, count: 0, chars: 0};
}
map[sp.key].count++;
if (sp.kind === 'number') stats.number++;
else if (sp.kind === 'name') stats.name++;
else if (sp.kind === 'bracket') stats.bracket++;
else stats.narration++;
} else if (cur) {
if (cur.text) cur.text += '\n' + raw;
else cur.text = raw;
stats.continuation++;
} else {
cur = { id: 'seg' + segments.length, speakerKey: '', speakerDisplay: '', text: raw, order: order++};
segments.push(cur);
stats.preamble++;
}
});
// 丢弃无正文的说话人段（如末尾孤标签、连续空标签），并按最终内容重算次数、字数、顺位与格式统计
segments = segments.filter(function (seg) { return !seg.speakerKey || seg.text.trim().length > 0; });
segments.forEach(function (seg, i) { seg.order = i; });
Object.keys(map).forEach(function (k) { map[k].count = 0; map[k].chars = 0; });
var seenOrder = 0;
var seenKey = {};
segments.forEach(function (seg) {
if (!seg.speakerKey || !map[seg.speakerKey]) return;
map[seg.speakerKey].count++;
map[seg.speakerKey].chars += seg.text.length;
if (!seenKey[seg.speakerKey]) { seenKey[seg.speakerKey] = 1; map[seg.speakerKey].order = seenOrder++; }
});
stats.number = 0; stats.name = 0; stats.bracket = 0; stats.narration = 0;
segments.forEach(function (seg) {
if (!seg.speakerKey) return;
var kd = seg.kind;
if (kd === 'number') stats.number++;
else if (kd === 'name') stats.name++;
else if (kd === 'bracket') stats.bracket++;
else if (kd === 'narration') stats.narration++;
});
var speakers = Object.keys(map).map(function (k) { return map[k];})
.filter(function (sp) { return sp.count > 0; })
.sort(function (a, b) { return a.order - b.order;});
return { segments: segments, speakers: speakers, stats: stats};
}

// 候选池匹配：精确 > 候选以提取名为前缀（王五 vs 王五主任）> 提取名以候选为前缀
function matchCandidate(name, candidates) {
var i;
for (i = 0; i < candidates.length; i++) if (candidates[i] === name) return { name: candidates[i], conf: 'high'};
for (i = 0; i < candidates.length; i++) if (candidates[i].indexOf(name) === 0 && name.length >= 2) return { name: candidates[i], conf: 'medium'};
for (i = 0; i < candidates.length; i++) if (name.indexOf(candidates[i]) === 0 && candidates[i].length >= 2) return { name: candidates[i], conf: 'medium'};
return null;
}

// 从一个人全部发言里找自我介绍线索，推荐候选姓名。返回 {name, conf, source} 或 null。
// 线索：我叫X；我是X；我是某部/某组/某中心的X；我是某部（无名时推荐该部门候选）。
function recommendName(allText, candidates) {
var text = allText || '';
var m, hit, name, after, deptMarkers, j, cut, deptName;
m = text.match(/我叫([\u4e00-\u9fa5]{2,4})/);
if (m) {
hit = matchCandidate(m[1], candidates);
if (hit) return { name: hit.name, conf: hit.conf, source: '我叫' + m[1]};
}
m = text.match(/我是([\u4e00-\u9fa5]{1,12})/);
if (m) {
after = m[1];
// 先试“部门 + 姓名”：取最后一个部门字（部/组/中心/处/科/室）之后的 2-4 字当姓名
deptMarkers = [];
for (j = 0; j < after.length; j++) {
if ('部组处科室'.indexOf(after[j]) >= 0) deptMarkers.push(j);
if (after.slice(j, j + 2) === '中心') deptMarkers.push(j + 1);
}
for (j = deptMarkers.length - 1; j >= 0; j--) {
cut = after.slice(deptMarkers[j] + 1);
if (cut.charAt(0) === '的') cut = cut.slice(1);
cut = cut.slice(0, 4);
if (cut.length >= 2) {
hit = matchCandidate(cut, candidates);
if (hit) return { name: hit.name, conf: hit.conf, source: '我是…' + cut};
}
}
// 再试直接姓名：我是之后的前 2-4 字
if (after.length >= 2) {
name = after.slice(0, 4);
hit = matchCandidate(name, candidates) || matchCandidate(after.slice(0, 2), candidates) || matchCandidate(after.slice(0, 3), candidates);
if (hit) return { name: hit.name, conf: hit.conf, source: '我是' + name};
}
// 最后试部门线索：我是某部，且候选池里有该部门名
deptName = after.replace(/(部|组|中心|处|科|室).*$/, function (w, p) { return p;});
for (j = 0; j < candidates.length; j++) {
if (candidates[j] === deptName || after.indexOf(candidates[j]) === 0) {
return { name: candidates[j], conf: 'medium', source: '我是…' + candidates[j]};
}
}
}
return null;
}

var api = {
NON_NAME: NON_NAME,
stripTimestamp: stripTimestamp,
matchSpeaker: matchSpeaker,
matchStandaloneLabel: matchStandaloneLabel,
parseTranscript: parseTranscript,
matchCandidate: matchCandidate,
recommendName: recommendName
};
if (typeof module!== 'undefined' && module.exports) module.exports = api;
else root.ToolCParse = api;
})(typeof window!== 'undefined'? window: globalThis);
