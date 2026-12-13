// tool-c V10 应用层（原生 JS，无构建）：状态 + 持久化 + 撤销 + 渲染 + 交互。
// 依赖：ToolCParse（解析）、ToolCLogic（业务）、ToolCDocx（docx）。注意：不在任何字符串里用全角方括号。
(function () {
  'use strict';
  var Parse = window.ToolCParse, Logic = window.ToolCLogic, Docx = window.ToolCDocx;
  var LS_KEY = 'toolc-v10-state';
  var OLD_KEY = 'meeting_speaker_matcher_v9_data';

  // ---------- 工具 ----------
  function $(sel, root) { return (root || document).querySelector(sel); }
  function $$(sel, root) { return Array.prototype.slice.call((root || document).querySelectorAll(sel)); }
  function esc(s) {
    return (s == null ? '' : String(s)).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  function toast(msg, isErr) {
    var t = $('#toast');
    if (!t) return;
    t.textContent = msg;
    t.className = 'toast show' + (isErr ? ' err' : '');
    clearTimeout(t._timer);
    t._timer = setTimeout(function () { t.className = 'toast'; }, 3200);
  }
  function download(filename, blob) {
    var a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 500);
  }
  function downloadText(filename, text, withBom) {
    var prefix = withBom ? '\ufeff' : '';
    download(filename, new Blob([prefix + text], { type: 'text/plain;charset=utf-8' }));
  }
  async function copyText(text) {
    try { await navigator.clipboard.writeText(text); toast('已复制到剪贴板'); return; }
    catch (e) {}
    try {
      var ta = document.createElement('textarea');
      ta.value = text; ta.style.position = 'fixed'; ta.style.opacity = '0';
      document.body.appendChild(ta); ta.select();
      document.execCommand('copy'); ta.remove();
      toast('已复制到剪贴板');
    } catch (e2) { toast('复制失败，请手动选取复制', true); }
  }

  // ---------- 状态 ----------
  var S = {
    transcript: '', segments: [], speakers: [],
    candidates: Logic.DEFAULT_CANDIDATES.slice(), rules: [],
    meetingRoster: [],
    result: '', resultDirty: false,
    currentKey: null, currentSegIdx: 0,
    sortMode: 'order', showUnmatchedOnly: false, searchQuery: '',
    flowTab: 'flow', flowSearch: '', flowOnlyCurrent: false, flowContext: false,
    reFilterMin: 0, reSearch: '',
    fontSize: 15, cardsCollapsed: false,
    undoStack: [], redoStack: []
  };
  var saveTimer = null;
  function saveSoon() {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(saveNow, 300);
  }
  function saveNow() {
    try {
      var mappings = {};
      S.speakers.forEach(function (s) {
        mappings[s.key] = { mapped: s.mapped, role: s.role, enabled: s.enabled, pending: s.pending };
      });
      var data = {
        transcript: S.transcript, candidates: S.candidates, rules: S.rules,
        mappings: mappings, result: S.result, fontSize: S.fontSize, currentKey: S.currentKey, cardsCollapsed: S.cardsCollapsed, meetingRoster: (S.meetingRoster || []).filter(function (n) { return S.candidates.indexOf(n) >= 0; })
      };
      window.localStorage.setItem(LS_KEY, JSON.stringify(data));
    } catch (e) {}
  }
  function snapshot() {
    var mappings = {};
    S.speakers.forEach(function (s) { mappings[s.key] = { mapped: s.mapped, role: s.role, enabled: s.enabled, pending: s.pending }; });
    return JSON.stringify({ transcript: S.transcript, candidates: S.candidates.slice(), rules: JSON.parse(JSON.stringify(S.rules)), mappings: mappings, result: S.result });
  }
  function restoreSnapshot(json) {
    try {
      var d = JSON.parse(json);
      S.transcript = d.transcript || '';
      S.candidates = d.candidates || [];
      S.rules = d.rules || [];
      S.result = d.result || '';
      S.resultDirty = false;
      refreshParse(d.mappings || {});
      renderAll();
      saveSoon();
    } catch (e) {}
  }
  function pushUndo() {
    S.undoStack.push(snapshot());
    if (S.undoStack.length > 50) S.undoStack.shift();
    S.redoStack = [];
    updateUndoButtons();
  }
  function updateUndoButtons() {
    var u = $('#btnUndo'), r = $('#btnRedo');
    if (u) { u.disabled = !S.undoStack.length; u.title = '撤销 (剩余 ' + S.undoStack.length + ')'; }
    if (r) { r.disabled = !S.redoStack.length; r.title = '重做 (剩余 ' + S.redoStack.length + ')'; }
  }

  // 由 transcript 重解析，保留旧映射（key 相同则沿用）
  function refreshParse(prevMappings) {
    var parsed = Parse.parseTranscript(S.transcript);
    S.segments = parsed.segments;
    S.parsedStats = parsed.stats;
    S.speakers = Logic.buildSpeakerState(parsed, prevMappings || currentMappings());
    if (S.currentKey && !S.speakers.some(function (s) { return s.key === S.currentKey; })) S.currentKey = null;
    if (!S.currentKey && S.speakers.length) S.currentKey = S.speakers[0].key;
  }
  function currentMappings() {
    var m = {};
    S.speakers.forEach(function (s) { m[s.key] = { mapped: s.mapped, role: s.role, enabled: s.enabled, pending: s.pending }; });
    return m;
  }
  function speakerByKey(key) {
    for (var i = 0; i < S.speakers.length; i++) if (S.speakers[i].key === key) return S.speakers[i];
    return null;
  }
  function speakerSegments(key) {
    return S.segments.filter(function (seg) { return seg.speakerKey === key; });
  }
  function speakerAllText(key) {
    return speakerSegments(key).map(function (seg) { return seg.text; }).join('\n');
  }
  function activeCandidates() {
    return Logic.activeCandidates(S.candidates, S.meetingRoster);
  }
  // 已分配给其他说话人的姓名（exceptKey 除外）；下拉与推荐时剔除，避免一人多配
  function usedNames(exceptKey) {
    var used = {};
    S.speakers.forEach(function (s) {
      if (s.mapped && s.key !== exceptKey) used[s.mapped] = true;
    });
    return used;
  }
  function availableCandidates(exceptKey) {
    var used = usedNames(exceptKey);
    return activeCandidates().filter(function (c) { return !used[c]; });
  }
  function recommendationFor(key) {
    var sp = speakerByKey(key);
    if (!sp || sp.mapped) return null;
    return Parse.recommendName(speakerAllText(key), availableCandidates(key));
  }

  // ---------- 渲染 ----------
  function renderAll() {
    renderSteps(); renderProgress(); renderStats(); renderRoster(); renderRules();
    renderPending(); renderFlow(); renderDetail(); renderResult(); updateUndoButtons();
  }
  function renderSteps() {
    var st = Logic.computeStats(S.transcript, S.speakers);
    var steps = [
      { label: '1. 导入', done: !!S.transcript.trim(), hint: '导入或粘贴转写稿' },
      { label: '2. 提取', done: S.speakers.length > 0, hint: '点“提取说话人”识别说话人' },
      { label: '3. 确认', done: S.speakers.length > 0 && S.speakers.filter(function (s) { return s.enabled; }).every(function (s) { return !!s.mapped; }), hint: '把每个说话人对应到真人' },
      { label: '4. 生成', done: !!S.result.trim(), hint: '点“生成整理文本”出整理稿' }
    ];
    var cur = 0;
    for (var i = 0; i < steps.length; i++) { if (!steps[i].done) { cur = i; break; } if (i === steps.length - 1) cur = 3; }
    var el = $('#steps');
    if (!el) return;
    el.innerHTML = steps.map(function (s, i) {
      var cls = s.done ? 'done' : (i === cur ? 'current' : 'todo');
      return '<span class="step ' + cls + '" title="' + esc(s.hint) + '">' + (s.done ? '✓ ' : '') + esc(s.label) + '</span>';
    }).join('<span class="step-arrow">→</span>');
  }
  function renderProgress() {
    var el = $('#progressStrip');
    if (!el) return;
    if (!S.speakers.length) {
      el.textContent = S.transcript.trim() ? '已导入转写稿，点“1. 提取说话人”开始识别。' : '导入转写稿后，点“1. 提取说话人”开始。';
      return;
    }
    var st = Logic.computeStats(S.transcript, S.speakers);
    var enabled = S.speakers.filter(function (s) { return s.enabled; }).length;
    el.textContent = '进度：已解析 ' + st.speakerCount + ' 人 · 已匹配 ' + st.matched + '/' + enabled + ' · 待确认 ' + st.pending + ' 位 · 未匹配 ' + st.unmapped + ' 位';
  }
  function renderStats() {
    var st = Logic.computeStats(S.transcript, S.speakers);
    function set(id, v) { var el = $(id); if (el) el.textContent = v; }
    set('#statChars', st.chars);
    set('#statLines', st.lines);
    set('#statSpeakers', st.speakerCount);
    set('#statMatched', st.matched);
    var ps = $('#parseStats');
    if (ps) {
      if (!S.speakers.length) ps.textContent = '尚未提取：支持“说话人N：”“姓名：”“[姓名]”“旁白：”及行首时间戳，续行自动并入上一段。';
      else {
        var p = S.parsedStats || {};
        ps.textContent = '识别格式：说话人N ' + (p.number || 0) + ' 段 · 姓名冒号 ' + (p.name || 0) + ' 段 · 括号姓名 ' + (p.bracket || 0) + ' 段 · 旁白 ' + (p.narration || 0) + ' 段 · 续行 ' + (p.continuation || 0) + ' 行 · 文头 ' + (p.preamble || 0) + ' 行';
      }
    }
    var cs = $('#candStats');
    if (cs) {
      var alloc = activeCandidates().length;
      cs.textContent = '已解析：' + st.speakerCount + ' 人　可分配：' + alloc + ' 人　已匹配：' + st.matched + ' 人';
    }
    var rc = $('#ruleCount');
    if (rc) rc.textContent = '当前生效规则：' + S.rules.length + ' / ' + S.rules.length + ' 条';
  }
  function renderRoster() {
    var wrap = $('#rosterList');
    var cnt = $('#rosterCount');
    var roster = (S.meetingRoster || []).filter(function (n) { return S.candidates.indexOf(n) >= 0; });
    if (cnt) {
      cnt.textContent = roster.length ? ('本次会议：' + roster.length + ' 人（已过滤）') : '本次会议：未选择（全部可用）';
    }
    if (!wrap) return;
    if (!S.candidates.length) {
      wrap.innerHTML = '<div class="empty">暂无姓名候选项</div>';
      return;
    }
    wrap.innerHTML = S.candidates.map(function (name) {
      var on = roster.indexOf(name) >= 0;
      return '<button type="button" class="roster-chip' + (on ? ' on' : '') + '" data-name="' + esc(name) + '">' + (on ? '✓ ' : '') + esc(name) + '</button>';
    }).join('');
    $$('.roster-chip', wrap).forEach(function (btn) {
      btn.addEventListener('click', function () { toggleRoster(btn.getAttribute('data-name')); });
    });
  }
  function toggleRoster(name) {
    var i = S.meetingRoster.indexOf(name);
    if (i >= 0) S.meetingRoster.splice(i, 1);
    else S.meetingRoster.push(name);
    renderRoster(); renderPending(); renderDetail(); renderStats(); saveSoon();
  }

  function renderRules() {
    var wrap = $('#ruleList');
    if (!wrap) return;
    if (!S.rules.length) {
      wrap.innerHTML = '<div class="empty">暂无批量替换规则，可用于校正同音词、部门专有名词等</div>';
      return;
    }
    wrap.innerHTML = S.rules.map(function (r, i) {
      return '<div class="rule-row" data-i="' + i + '">' +
        '<span class="rule-group">' + esc(r.group || '自定义') + '</span>' +
        '<span class="rule-pair">' + esc(r.find) + ' <span class="rule-arrow">→</span> ' + esc(r.replace) + '</span>' +
        '<span class="rule-ops">' +
        '<button type="button" data-act="up" title="上移">↑</button>' +
        '<button type="button" data-act="down" title="下移">↓</button>' +
        '<button type="button" data-act="del" title="删除">(删除)</button>' +
        '</span></div>';
    }).join('');
    $$('.rule-row', wrap).forEach(function (row) {
      var i = parseInt(row.getAttribute('data-i'), 10);
      $$('button', row).forEach(function (btn) {
        btn.addEventListener('click', function () {
          var act = btn.getAttribute('data-act');
          if (act === 'del') deleteRule(i);
          else if (act === 'up') moveRule(i, -1);
          else if (act === 'down') moveRule(i, 1);
        });
      });
    });
  }
  function pendingFiltered() {
    var q = (S.searchQuery || '').trim();
    var list = S.speakers.slice();
    if (S.showUnmatchedOnly) list = list.filter(function (s) { return s.enabled && !s.mapped; });
    if (q) list = list.filter(function (s) { return s.display.indexOf(q) >= 0 || (s.mapped && s.mapped.indexOf(q) >= 0); });
    if (S.sortMode === 'count') list.sort(function (a, b) { return b.count - a.count; });
    else if (S.sortMode === 'chars') list.sort(function (a, b) { return b.chars - a.chars; });
    else if (S.sortMode === 'unmatched') list.sort(function (a, b) { return ((a.enabled && !a.mapped) ? 0 : 1) - ((b.enabled && !b.mapped) ? 0 : 1) || (a.order - b.order); });
    else list.sort(function (a, b) { return a.order - b.order; });
    return list;
  }
  function statusBadge(s) {
    if (!s.enabled) return '<span class="badge unused">未选用</span>';
    if (s.mapped) return '<span class="badge matched">已匹配</span>';
    if (s.pending) return '<span class="badge pending">待确认</span>';
    return '<span class="badge unmatched">未匹配</span>';
  }
  function mappingSelectHTML(s) {
    var pool = availableCandidates(s.key);
    var opts = '<option value="">-- 选择匹配姓名 --</option>';
    if (s.mapped && pool.indexOf(s.mapped) < 0) {
      opts += '<option value="' + esc(s.mapped) + '" selected>' + esc(s.mapped) + '（非本次会议）</option>';
    }
    opts += pool.map(function (c) {
      return '<option value="' + esc(c) + '"' + (s.mapped === c ? ' selected' : '') + '>' + esc(c) + '</option>';
    }).join('');
    return '<select class="map-select" data-key="' + esc(s.key) + '">' + opts + '</select>';
  }
  function renderPending() {
    var wrap = $('#pendingList');
    if (!wrap) return;
    var savedScroll = wrap.scrollTop;
    var pc = $('#pendingCount');
    if (pc) pc.textContent = '共 ' + S.speakers.filter(function (s) { return s.enabled && !s.mapped; }).length + ' 位';
    if (!S.speakers.length) {
      wrap.innerHTML = '<div class="empty">尚未提取到说话人，请在上方点击“1. 提取说话人”</div>';
      return;
    }
    var list = pendingFiltered();
    if (!list.length) {
      wrap.innerHTML = '<div class="empty">没有找到符合当前筛选条件的说话人</div>';
      return;
    }
    wrap.innerHTML = list.map(function (s) {
      var rec = recommendationFor(s.key);
      var recHTML = '';
      if (rec && !s.mapped) {
        recHTML = '<div class="rec">推荐：' + esc(rec.name) + '（' + (rec.conf === 'high' ? '高' : '中') + '置信，线索：' + esc(rec.source) + '） <button type="button" class="mini-btn" data-act="apply-rec" data-key="' + esc(s.key) + '" data-name="' + esc(rec.name) + '">采用</button></div>';
      }
      return '<div class="speaker-card' + (S.currentKey === s.key ? ' selected' : '') + '" data-key="' + esc(s.key) + '">' +
        '<div class="sp-head"><span class="sp-name">' + esc(s.display) + '</span> ' + statusBadge(s) +
        (s.role ? '<span class="badge role">' + esc(s.role) + '</span>' : '') + '</div>' +
        '<div class="sp-meta">发言 ' + s.count + ' 次 · 字数 ' + s.chars + ' 字 · 顺位 #' + (s.order + 1) + '</div>' +
        '<div class="sp-map">' + mappingSelectHTML(s) + '</div>' + recHTML +
        '<div class="sp-ops">' +
        '<button type="button" data-act="locate" data-key="' + esc(s.key) + '">定位最近</button>' +
        '<button type="button" data-act="toggle-pending" data-key="' + esc(s.key) + '">' + (s.pending ? '取消待确认' : '标记待确认') + '</button>' +
        '<button type="button" data-act="clear-map" data-key="' + esc(s.key) + '">清除匹配</button>' +
        '</div></div>';
    }).join('');
    $$('.speaker-card', wrap).forEach(function (card) {
      card.addEventListener('click', function (e) {
        if (e.target.closest('button, select, input')) return;
        selectSpeaker(card.getAttribute('data-key'));
      });
    });
    $$('.map-select', wrap).forEach(function (sel) {
      sel.addEventListener('change', function () { setMapping(sel.getAttribute('data-key'), sel.value || null); });
    });
    $$('button[data-act]', wrap).forEach(function (btn) {
      btn.addEventListener('click', function (e) {
        e.stopPropagation();
        var act = btn.getAttribute('data-act'), key = btn.getAttribute('data-key');
        if (act === 'locate') locateNearest(key);
        else if (act === 'toggle-pending') togglePending(key);
        else if (act === 'clear-map') setMapping(key, null);
        else if (act === 'apply-rec') setMapping(key, btn.getAttribute('data-name'));
      });
    });
    if (wrap) wrap.scrollTop = savedScroll;
  }
  function highlightSearch(text, q) {
    if (!q) return esc(text);
    var idx = text.indexOf(q);
    if (idx < 0) return esc(text);
    var out = '', pos = 0;
    while (idx >= 0) {
      out += esc(text.slice(pos, idx)) + '<mark>' + esc(q) + '</mark>';
      pos = idx + q.length;
      idx = text.indexOf(q, pos);
    }
    return out + esc(text.slice(pos));
  }
  function renderFlow() {
    var wrap = $('#flowList');
    if (!wrap) return;
    var cur = speakerByKey(S.currentKey);
    var q = (S.flowSearch || '').trim();
    function segCard(seg, isAnchor) {
      var sp = speakerByKey(seg.speakerKey);
      var label = seg.speakerKey ? (sp && sp.mapped ? sp.mapped : seg.speakerDisplay) : '文头';
      var ctxHTML = '';
      if (S.flowContext) {
        var idx = S.segments.indexOf(seg);
        if (idx > 0) ctxHTML += '<div class="ctx">上文：' + esc(S.segments[idx - 1].speakerDisplay || '文头') + '：' + esc(S.segments[idx - 1].text.slice(0, 80)) + '</div>';
        if (idx < S.segments.length - 1) ctxHTML += '<div class="ctx">下文：' + esc(S.segments[idx + 1].speakerDisplay || '文头') + '：' + esc(S.segments[idx + 1].text.slice(0, 80)) + '</div>';
      }
      return '<div class="seg-card' + (isAnchor ? ' anchor' : '') + '" data-seg="' + seg.id + '">' +
        '<div class="seg-head"><span>第 ' + (seg.order + 1) + ' 段</span> <span>' + esc(label) + '</span>' + (isAnchor ? '<span class="badge anchor-badge">当前锚点</span>' : '') + '</div>' +
        ctxHTML +
        '<div class="seg-text">' + highlightSearch(seg.text, q) + '</div>' +
        '<div class="seg-ops"><button type="button" data-act="to-original" data-seg="' + seg.id + '">原文定位</button>' +
        '<button type="button" data-act="set-anchor" data-seg="' + seg.id + '">切换至此</button></div></div>';
    }
    if (S.flowTab === 'original') {
      var all = S.segments;
      if (q) all = all.filter(function (seg) { return seg.text.indexOf(q) >= 0 || (seg.speakerDisplay && seg.speakerDisplay.indexOf(q) >= 0); });
      if (!all.length) { wrap.innerHTML = '<div class="empty">暂无会议对话记录，请先在上方输入或导入转写稿</div>'; return; }
      wrap.innerHTML = all.map(function (seg) { return segCard(seg, seg.id === currentAnchorId()); }).join('');
    } else {
      if (!cur) { wrap.innerHTML = '<div class="empty">点击左侧说话人开始联动预览</div>'; return; }
      var segs = speakerSegments(cur.key);
      if (S.flowOnlyCurrent) {
        var only = segs[S.currentSegIdx] || segs[0];
        if (!only) { wrap.innerHTML = '<div class="empty">该说话人暂无发言记录</div>'; return; }
        wrap.innerHTML = segCard(only, true);
      } else {
        if (!segs.length) { wrap.innerHTML = '<div class="empty">暂无发言记录</div>'; return; }
        wrap.innerHTML = segs.map(function (seg) { return segCard(seg, seg.id === currentAnchorId()); }).join('');
      }
    }
    $$('.seg-card button[data-act]', wrap).forEach(function (btn) {
      btn.addEventListener('click', function () {
        var act = btn.getAttribute('data-act'), id = btn.getAttribute('data-seg');
        var seg = null;
        for (var i = 0; i < S.segments.length; i++) if (S.segments[i].id === id) { seg = S.segments[i]; break; }
        if (!seg) return;
        if (act === 'to-original') {
          setAnchor(seg);
          S.flowTab = 'original';
          var t1 = $('#tabFlow'), t2 = $('#tabOriginal');
          if (t1) t1.classList.remove('active');
          if (t2) t2.classList.add('active');
          renderFlow();
          scrollToSeg(id);
        } else if (act === 'set-anchor') {
          setAnchor(seg);
        }
      });
    });
  }
  function currentAnchorId() {
    var cur = speakerByKey(S.currentKey);
    if (!cur) return null;
    var segs = speakerSegments(cur.key);
    var seg = segs[S.currentSegIdx] || segs[0];
    return seg ? seg.id : null;
  }
  function scrollToSeg(id) {
    setTimeout(function () {
      var el = document.querySelector('.seg-card[data-seg="' + id + '"]');
      if (el) el.scrollIntoView({ block: 'center', behavior: 'smooth' });
    }, 50);
  }
  function scrollPendingToSelected() {
    setTimeout(function () {
      var card = document.querySelector('#pendingList .speaker-card.selected');
      if (card) card.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
    }, 50);
  }
  function renderDetail() {
    var pane = $('#detailPane');
    if (!pane) return;
    var cur = speakerByKey(S.currentKey);
    if (!cur) {
      pane.innerHTML = '<div class="empty">当前未选择说话人<br>在左侧列表点击任意说话人，或在右侧原文中点击发言人标签查看详细汇总</div>';
      return;
    }
    var segs = speakerSegments(cur.key);
    var avg = segs.length ? Math.round(cur.chars / segs.length) : 0;
    var rec = recommendationFor(cur.key);
    var recHTML = '';
    if (rec && !cur.mapped) {
      recHTML = '<div class="rec">推荐：' + esc(rec.name) + '（' + (rec.conf === 'high' ? '高' : '中') + '置信，线索：' + esc(rec.source) + '） <button type="button" class="mini-btn" id="detailApplyRec">采用</button></div>';
    }
    pane.innerHTML =
      '<div class="detail-head"><span class="sp-name">' + esc(cur.display) + '</span> ' + statusBadge(cur) + '</div>' +
      '<div class="detail-meta">出现顺位 #' + (cur.order + 1) + ' · 发言次数 ' + cur.count + ' · 平均段长 ' + avg + ' 字/段</div>' +
      '<div class="detail-row"><label>角色标注：</label><input id="detailRole" type="text" placeholder="例如：主持人" value="' + esc(cur.role || '') + '"></div>' +
      '<div class="detail-row"><label>匹配姓名：</label><span id="detailMapWrap">' + mappingSelectHTML(cur) + '</span></div>' +
      recHTML +
      '<div class="detail-title">全部发言摘录（' + segs.length + ' 段）</div>' +
      '<div class="excerpt-list">' + segs.map(function (seg) {
        return '<div class="excerpt" data-seg="' + seg.id + '">' + esc(seg.text.slice(0, 120)) + (seg.text.length > 120 ? '…' : '') + '</div>';
      }).join('') + '</div>' +
      '<button type="button" class="primary-btn" id="detailLocate">原文定位</button>';
    var roleInput = $('#detailRole');
    if (roleInput) roleInput.addEventListener('change', function () { setRole(cur.key, roleInput.value.trim()); });
    var sel = $('#detailMapWrap select');
    if (sel) sel.addEventListener('change', function () { setMapping(cur.key, sel.value || null); });
    var applyBtn = $('#detailApplyRec');
    if (applyBtn && rec) applyBtn.addEventListener('click', function () { setMapping(cur.key, rec.name); });
    $$('.excerpt', pane).forEach(function (ex) {
      ex.addEventListener('click', function () {
        var id = ex.getAttribute('data-seg');
        var seg = null;
        for (var i = 0; i < S.segments.length; i++) if (S.segments[i].id === id) { seg = S.segments[i]; break; }
        if (seg) setAnchor(seg);
      });
    });
    var loc = $('#detailLocate');
    if (loc) loc.addEventListener('click', function () {
      S.currentSegIdx = 0;
      S.flowTab = 'original';
      var t1 = $('#tabFlow'), t2 = $('#tabOriginal');
      if (t1) t1.classList.remove('active');
      if (t2) t2.classList.add('active');
      renderFlow();
      var first = segs[0];
      if (first) scrollToSeg(first.id);
      scrollPendingToSelected();
    });
  }
  function renderResult() {
    var ta = $('#resultInput');
    if (ta && document.activeElement !== ta) ta.value = S.result || '';
    var rs = $('#resultStats');
    if (rs) {
      var lines = (S.result || '').split(/\r\n|\r|\n/).filter(function (l) { return l.trim().length > 0; }).length;
      rs.textContent = '整理后字数：' + (S.result || '').length + ' 字 | 总行数：' + lines + ' 行';
    }
  }

  // ---------- 操作 ----------
  function selectSpeaker(key) {
    S.currentKey = key;
    var segs = speakerSegments(key);
    S.currentSegIdx = 0;
    renderPending(); renderFlow(); renderDetail(); renderStats(); saveSoon();
  }
  function setAnchor(seg) {
    if (!seg) return;
    if (seg.speakerKey) {
      S.currentKey = seg.speakerKey;
      var segs = speakerSegments(seg.speakerKey);
      for (var i = 0; i < segs.length; i++) if (segs[i].id === seg.id) { S.currentSegIdx = i; break; }
    }
    renderPending(); renderFlow(); renderDetail();
    scrollToSeg(seg.id);
    scrollPendingToSelected();
  }
  function locateNearest(key) {
    var segs = speakerSegments(key);
    if (!segs.length) { toast('该说话人暂无发言记录', true); return; }
    var pane = $('#flowList');
    var viewportOrder = null;
    if (pane) {
      var cards = $$('.seg-card', pane);
      var rect = pane.getBoundingClientRect();
      for (var i = 0; i < cards.length; i++) {
        var r = cards[i].getBoundingClientRect();
        if (r.bottom >= rect.top && r.top <= rect.top + rect.height * 0.5) {
          var id = cards[i].getAttribute('data-seg');
          for (var j = 0; j < S.segments.length; j++) if (S.segments[j].id === id) { viewportOrder = S.segments[j].order; break; }
          break;
        }
      }
    }
    var target = segs[0], best = Infinity;
    if (viewportOrder === null) {
      var cur = speakerByKey(key);
      var curSegs = segs;
      target = curSegs[S.currentSegIdx] || curSegs[0];
    } else {
      segs.forEach(function (seg) {
        var d = Math.abs(seg.order - viewportOrder);
        if (d < best) { best = d; target = seg; }
      });
    }
    S.currentKey = key;
    for (var k = 0; k < segs.length; k++) if (segs[k].id === target.id) { S.currentSegIdx = k; break; }
    S.flowTab = 'flow';
    var t1 = $('#tabFlow'), t2 = $('#tabOriginal');
    if (t1) t1.classList.add('active');
    if (t2) t2.classList.remove('active');
    renderPending(); renderFlow(); renderDetail();
    scrollToSeg(target.id);
    scrollPendingToSelected();
  }
  function setMapping(key, name) {
    var sp = speakerByKey(key);
    if (!sp) return;
    if (name) {
      var conflict = null;
      S.speakers.forEach(function (s) { if (s.key !== key && s.mapped === name) conflict = s; });
      if (conflict) {
        if (!window.confirm(name + '已分配给' + conflict.display + '，确定要改分配给' + sp.display + '吗？')) {
          renderPending(); renderDetail();
          return;
        }
      }
    }
    pushUndo();
    sp.mapped = name || null;
    if (sp.mapped) sp.pending = false;
    renderAll(); saveSoon();
  }
  function togglePending(key) {
    var sp = speakerByKey(key);
    if (!sp || sp.mapped) return;
    pushUndo();
    sp.pending = !sp.pending;
    renderAll(); saveSoon();
  }
  function setRole(key, role) {
    var sp = speakerByKey(key);
    if (!sp) return;
    pushUndo();
    sp.role = role;
    renderPending(); renderDetail(); saveSoon();
  }
  function setTranscript(text, sourceLabel) {
    pushUndo();
    S.transcript = text || '';
    S.segments = []; S.speakers = []; S.result = ''; S.resultDirty = false; S.currentKey = null; S.meetingRoster = [];
    var ta = $('#transcriptInput');
    if (ta) ta.value = S.transcript;
    renderAll(); saveSoon();
    if (sourceLabel) toast('已导入：' + sourceLabel + '（' + S.transcript.length + ' 字）');
  }
  async function importFile(file) {
    if (!file) return;
    var name = file.name || '';
    try {
      if (/\.txt$/i.test(name)) {
        var txt = await file.text();
        setTranscript(txt, name);
      } else if (/\.docx$/i.test(name)) {
        var buf = await file.arrayBuffer();
        var txt2 = await Docx.extractDocxText(buf, Docx.browserDecompress);
        setTranscript(txt2, name);
      } else {
        toast('仅支持 .docx 和 .txt 格式的会议转写文件', true);
      }
    } catch (e) {
      toast('读取失败：' + (e && e.message ? e.message : '未知错误'), true);
    }
  }
  function extractSpeakers() {
    if (!S.transcript.trim()) { toast('请先输入或导入会议原始文本', true); return; }
    pushUndo();
    refreshParse(currentMappings());
    renderAll(); saveSoon();
    if (!S.speakers.length) {
      toast('未在文本中识别到说话人格式（例：说话人1：xxx），支持说话人N、姓名冒号、[姓名]、旁白及行首时间戳', true);
    } else {
      var pre = S.speakers.filter(function (s) { return !!s.preMapped; }).length;
      toast('已识别 ' + S.speakers.length + ' 位说话人' + (pre ? '（其中 ' + pre + ' 位已自带姓名）' : ''));
    }
  }
  function generate() {
    if (!S.segments.length) { toast('请先提取说话人', true); return; }
    if (S.resultDirty) {
      if (!window.confirm('重新生成将覆盖你的手动修改，确定吗？')) return;
    }
    pushUndo();
    var gen = Logic.generateResult(S.segments, S.speakers, S.rules);
    S.result = gen.text;
    S.resultDirty = false;
    renderResult(); renderSteps(); renderProgress();
    saveSoon();
    toast('整理文本生成完毕！已应用说话人映射与批量规则' + (gen.ruleStats.total ? '（规则替换 ' + gen.ruleStats.total + ' 处）' : ''));
    var rc = $('#cardResult');
    if (rc) rc.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }
  function clearAll() {
    if (!window.confirm('确定要清空全部内容和历史记录吗？（姓名候选池与批量规则会保留，清空后可用撤销恢复）')) return;
    pushUndo();
    S.transcript = ''; S.segments = []; S.speakers = []; S.result = ''; S.resultDirty = false; S.currentKey = null; S.meetingRoster = [];
    var ta = $('#transcriptInput');
    if (ta) ta.value = '';
    renderAll(); saveSoon();
    toast('已清空全部内容');
  }
  function doUndo() {
    if (!S.undoStack.length) return;
    S.redoStack.push(snapshot());
    restoreSnapshot(S.undoStack.pop());
    updateUndoButtons();
    toast('已撤销上一步操作');
  }
  function doRedo() {
    if (!S.redoStack.length) return;
    S.undoStack.push(snapshot());
    restoreSnapshot(S.redoStack.pop());
    updateUndoButtons();
    toast('已重做操作');
  }
  function batchConfirmHigh() {
    var targets = [];
    var claimed = {};
    S.speakers.forEach(function (s) {
      if (!s.enabled || s.mapped) return;
      var rec = recommendationFor(s.key);
      if (rec && rec.conf === 'high' && !claimed[rec.name]) {
        claimed[rec.name] = true;
        targets.push({ key: s.key, name: rec.name });
      }
    });
    if (!targets.length) { toast('没有高置信推荐可确认', true); return; }
    pushUndo();
    targets.forEach(function (t) {
      var sp = speakerByKey(t.key);
      if (sp) { sp.mapped = t.name; sp.pending = false; }
    });
    renderAll(); saveSoon();
    toast('已批量确认 ' + targets.length + ' 位高置信推荐');
  }
  function moveUnmatched(dir) {
    var list = S.speakers.filter(function (s) { return s.enabled && !s.mapped; }).sort(function (a, b) { return a.order - b.order; });
    if (!list.length) { toast('所有选用的说话人均已完成匹配！'); return; }
    var idx = -1;
    for (var i = 0; i < list.length; i++) if (list[i].key === S.currentKey) { idx = i; break; }
    var next = idx < 0 ? (dir > 0 ? 0 : list.length - 1) : (idx + dir + list.length) % list.length;
    selectSpeaker(list[next].key);
    locateNearest(list[next].key);
  }
  function moveSegment(dir) {
    var cur = speakerByKey(S.currentKey);
    if (!cur) return;
    var segs = speakerSegments(cur.key);
    if (!segs.length) return;
    var ni = Math.max(0, Math.min(segs.length - 1, S.currentSegIdx + dir));
    S.currentSegIdx = ni;
    renderFlow();
    scrollToSeg(segs[ni].id);
  }

  // ---------- 二次确认弹窗（草稿制：取消不生效，确认才应用） ----------
  var reDraft = null;
  function openReModal() {
    if (!S.speakers.length) { toast('请先提取说话人', true); return; }
    reDraft = {};
    S.speakers.forEach(function (s) { reDraft[s.key] = { enabled: s.enabled, role: s.role }; });
    renderReModal();
    var m = $('#reModal');
    if (m) m.style.display = 'flex';
  }
  function closeReModal() {
    var m = $('#reModal');
    if (m) m.style.display = 'none';
    reDraft = null;
  }
  function renderReModal() {
    if (!reDraft) return;
    var q = (S.reSearch || '').trim();
    var min = S.reFilterMin || 0;
    var list = S.speakers.filter(function (s) {
      if (s.count < min) return false;
      if (q && s.display.indexOf(q) < 0 && !(s.mapped && s.mapped.indexOf(q) >= 0)) return false;
      return true;
    });
    var wrap = $('#reList');
    if (wrap) {
      wrap.innerHTML = list.map(function (s) {
        var d = reDraft[s.key] || { enabled: true, role: '' };
        return '<label class="re-row"><input type="checkbox" data-key="' + esc(s.key) + '" data-field="enabled"' + (d.enabled ? ' checked' : '') + '>' +
          '<span class="re-name">' + esc(s.display) + '</span>' +
          '<span class="re-meta">发言 ' + s.count + ' 次 · ' + s.chars + ' 字</span>' +
          '<input type="text" class="re-role" data-key="' + esc(s.key) + '" data-field="role" placeholder="角色标注，例如：主持人" value="' + esc(d.role || '') + '">' +
          '</label>';
      }).join('') || '<div class="empty">没有匹配到符合条件的说话人</div>';
      $$('input[data-field="enabled"]', wrap).forEach(function (cb) {
        cb.addEventListener('change', function () { reDraft[cb.getAttribute('data-key')].enabled = cb.checked; renderReStats(); });
      });
      $$('input[data-field="role"]', wrap).forEach(function (inp) {
        inp.addEventListener('change', function () { reDraft[inp.getAttribute('data-key')].role = inp.value.trim(); });
      });
    }
    renderReStats();
  }
  function renderReStats() {
    if (!reDraft) return;
    var n = 0, chars = 0, total = 0;
    S.speakers.forEach(function (s) {
      total += s.chars;
      if (reDraft[s.key] && reDraft[s.key].enabled) { n++; chars += s.chars; }
    });
    var el = $('#reStats');
    if (el) el.textContent = '已选用：' + n + ' 位；涵盖字数：' + chars + ' 字' + (total ? '（' + Math.round(chars * 100 / total) + '%）' : '');
  }
  function applyReModal() {
    if (!reDraft) return;
    pushUndo();
    S.speakers.forEach(function (s) {
      var d = reDraft[s.key];
      if (d) { s.enabled = d.enabled; s.role = d.role; }
    });
    closeReModal();
    renderAll(); saveSoon();
    toast('已确认选用');
  }

  // ---------- 上方三栏收起 ----------
  function applyCardsCollapsed() {
    document.body.classList.toggle('cards-collapsed', !!S.cardsCollapsed);
    var btn = $('#btnToggleCards');
    if (btn) btn.textContent = S.cardsCollapsed ? '显示上方三栏' : '隐藏上方三栏';
    saveSoon();
  }

  // ---------- 字号 ----------
  var fontStyleEl = null;
  function applyFontSize(px) {
    S.fontSize = px;
    if (!fontStyleEl) {
      fontStyleEl = document.createElement('style');
      fontStyleEl.id = 'toolc-font-style';
      document.head.appendChild(fontStyleEl);
    }
    fontStyleEl.textContent = 'textarea, [contenteditable="true"], .seg-text, .excerpt { font-size: ' + px + 'px !important; }';
    var lbl = $('#fontSizeLabel');
    if (lbl) lbl.textContent = px + 'px';
    saveSoon();
  }

  // ---------- 初始化 ----------
  function loadState() {
    var raw = null;
    try { raw = window.localStorage.getItem(LS_KEY); } catch (e) {}
    if (raw) {
      try {
        var d = JSON.parse(raw);
        S.transcript = d.transcript || '';
        S.candidates = (Array.isArray(d.candidates) && d.candidates.length) ? d.candidates : Logic.DEFAULT_CANDIDATES.slice();
        S.rules = Array.isArray(d.rules) ? d.rules : [];
        S.result = d.result || '';
        S.fontSize = (d.fontSize >= 13 && d.fontSize <= 19) ? d.fontSize : 15;
        S.currentKey = d.currentKey || null;
        S.cardsCollapsed = !!d.cardsCollapsed;
        S.meetingRoster = Array.isArray(d.meetingRoster) ? d.meetingRoster.filter(function (n) { return S.candidates.indexOf(n) >= 0; }) : [];
        refreshParse(d.mappings || {});
        if (S.transcript.trim()) toast('已恢复上次编辑内容');
        return;
      } catch (e) {}
    }
    var oldRaw = null;
    try { oldRaw = window.localStorage.getItem(OLD_KEY); } catch (e) {}
    if (oldRaw) {
      var mig = Logic.migrateOld(oldRaw);
      if (mig) {
        S.transcript = mig.transcript;
        if (mig.candidates.length) S.candidates = mig.candidates;
        S.rules = mig.rules || [];
        refreshParse(mig.mappings || {});
        toast('已从旧版恢复内容');
        saveSoon();
        return;
      }
    }
    S.candidates = Logic.DEFAULT_CANDIDATES.slice();
    refreshParse({});
  }
  function bindEvents() {
    function on(id, ev, fn) { var el = $(id); if (el) el.addEventListener(ev, fn); }
    on('#btnExtract', 'click', extractSpeakers);
    on('#btnReconfirm', 'click', openReModal);
    on('#btnGenerate', 'click', generate);
    on('#btnUndo', 'click', doUndo);
    on('#btnRedo', 'click', doRedo);
    on('#btnClearAll', 'click', clearAll);
    on('#btnBatchConfirm', 'click', batchConfirmHigh);
    on('#btnPrevUnmatched', 'click', function () { moveUnmatched(-1); });
    on('#btnNextUnmatched', 'click', function () { moveUnmatched(1); });
    on('#btnPrevSeg', 'click', function () { moveSegment(-1); });
    on('#btnNextSeg', 'click', function () { moveSegment(1); });
    on('#btnToggleCards', 'click', function () { S.cardsCollapsed = !S.cardsCollapsed; applyCardsCollapsed(); });
    on('#btnSample', 'click', function () {
      if (S.transcript.trim() && !window.confirm('载入示例将替换当前转写稿，确定吗？')) return;
      setTranscript(Logic.SAMPLE_TRANSCRIPT, null);
      S.candidates = Logic.SAMPLE_CANDIDATES.slice();
      renderStats();
      toast('已载入示例，可点“1. 提取说话人”试一遍');
    });
    var ta = $('#transcriptInput');
    if (ta) {
      ta.addEventListener('input', function () {
        S.transcript = ta.value;
        renderStats(); renderSteps(); renderProgress();
        saveSoon();
      });
    }
    var ra = $('#resultInput');
    if (ra) {
      ra.addEventListener('input', function () {
        S.result = ra.value;
        S.resultDirty = true;
        var rs = $('#resultStats');
        if (rs) {
          var lines = S.result.split(/\r\n|\r|\n/).filter(function (l) { return l.trim().length > 0; }).length;
          rs.textContent = '整理后字数：' + S.result.length + ' 字 | 总行数：' + lines + ' 行';
        }
        saveSoon();
      });
    }
    var dz = $('#dropZone'), fi = $('#fileInput');
    if (dz && fi) {
      dz.addEventListener('click', function () { fi.click(); });
      dz.addEventListener('dragover', function (e) { e.preventDefault(); dz.classList.add('dragover'); });
      dz.addEventListener('dragleave', function () { dz.classList.remove('dragover'); });
      dz.addEventListener('drop', function (e) {
        e.preventDefault(); dz.classList.remove('dragover');
        if (e.dataTransfer.files.length) importFile(e.dataTransfer.files[0]);
      });
      fi.addEventListener('change', function () {
        if (fi.files.length) importFile(fi.files[0]);
        fi.value = '';
      });
    }
    on('#btnCandParse', 'click', function () {
      var inp = $('#candPaste');
      if (!inp) return;
      var parts = inp.value.split(/[\s,、，]+/).map(function (s) { return s.trim(); }).filter(function (s) { return !!s; });
      var added = [];
      parts.forEach(function (p) { if (S.candidates.indexOf(p) < 0) { S.candidates.push(p); added.push(p); } });
      inp.value = '';
      if (!added.length) { toast('没有新增（均已存在或为空）', true); return; }
      pushUndo(); renderRoster(); renderPending(); renderDetail(); renderStats(); saveSoon();
      toast('已新增 ' + added.length + ' 个姓名');
    });
    on('#btnCandAdd', 'click', function () {
      var inp = $('#candQuick');
      if (!inp) return;
      var v = inp.value.trim();
      if (!v) return;
      if (S.candidates.indexOf(v) >= 0) { toast('该姓名已存在', true); return; }
      pushUndo();
      S.candidates.push(v);
      inp.value = '';
      renderRoster(); renderPending(); renderDetail(); renderStats(); saveSoon();
      toast('已新增：' + v);
    });
    on('#btnCandClear', 'click', function () {
      if (!S.candidates.length) return;
      if (!window.confirm('确定要清空全部参会人姓名吗？')) return;
      pushUndo();
      S.candidates = [];
      S.meetingRoster = [];
      renderRoster(); renderPending(); renderDetail(); renderStats(); saveSoon();
      toast('已清空姓名候选池');
    });
    on('#btnCandDefault', 'click', function () {
      if (S.candidates.length && !window.confirm('确定要用默认参考名单替换当前姓名吗？当前姓名将被覆盖。')) return;
      pushUndo();
      S.candidates = Logic.DEFAULT_CANDIDATES.slice();
      renderRoster(); renderPending(); renderDetail(); renderStats(); saveSoon();
      toast('已恢复默认参考名单');
    });
    on('#btnRosterAll', 'click', function () {
      S.meetingRoster = S.candidates.slice();
      renderRoster(); renderPending(); renderDetail(); renderStats(); saveSoon();
    });
    on('#btnRosterClear', 'click', function () {
      S.meetingRoster = [];
      renderRoster(); renderPending(); renderDetail(); renderStats(); saveSoon();
    });
    on('#btnRuleAdd', 'click', function () {
      var f = $('#ruleFind'), r = $('#ruleReplace'), g = $('#ruleGroup');
      if (!f || !f.value.trim()) { toast('请填写查找词', true); return; }
      pushUndo();
      S.rules.push({ find: f.value.trim(), replace: r ? r.value : '', group: g ? g.value : '自定义' });
      f.value = '';
      if (r) r.value = '';
      renderRules(); renderStats(); saveSoon();
      toast('已添加规则');
    });
    on('#btnRuleClear', 'click', function () {
      if (!S.rules.length) return;
      if (!window.confirm('确定要清空全部批量替换规则吗？')) return;
      pushUndo();
      S.rules = [];
      renderRules(); renderStats(); saveSoon();
      toast('已清空全部规则');
    });
    on('#btnRulePreview', 'click', function () {
      if (!S.rules.length) { toast('暂无规则', true); return; }
      if (!S.segments.length) { toast('请先提取说话人', true); return; }
      var base = Logic.generateResult(S.segments, S.speakers, []).text;
      var ap = Logic.applyRulesToText(base, S.rules);
      var pane = $('#rulePreview'), txt = $('#rulePreviewText'), cnt = $('#rulePreviewCounts');
      if (pane) pane.style.display = '';
      if (txt) txt.value = ap.text;
      if (cnt) {
        var parts = S.rules.map(function (r, i) { return r.find + '→' + r.replace + '（' + ap.perRule[i] + ' 处）'; });
        cnt.textContent = '共替换 ' + ap.total + ' 处：' + parts.join('；');
      }
    });
    on('#btnRuleExport', 'click', function () {
      downloadText('批量替换规则.json', Logic.exportRulesJSON(S.rules), false);
      toast('已导出规则');
    });
    on('#btnRuleImport', 'click', function () { var fi2 = $('#ruleFileInput'); if (fi2) fi2.click(); });
    var rfi = $('#ruleFileInput');
    if (rfi) {
      rfi.addEventListener('change', async function () {
        if (!rfi.files.length) return;
        try {
          var text = await rfi.files[0].text();
          var res = Logic.importRulesJSON(text, S.rules);
          if (res.error) { toast(res.error, true); return; }
          pushUndo();
          S.rules = S.rules.concat(res.added);
          renderRules(); renderStats(); saveSoon();
          toast('导入成功：新增 ' + res.added.length + ' 条，跳过重复 ' + res.skipped + ' 条');
        } catch (e) { toast('导入失败：' + (e && e.message ? e.message : ''), true); }
        rfi.value = '';
      });
    }
    on('#pendingSearch', 'input', function (e) { S.searchQuery = e.target.value; renderPending(); });
    on('#pendingUnmatchedOnly', 'change', function (e) { S.showUnmatchedOnly = e.target.checked; renderPending(); });
    on('#pendingSort', 'change', function (e) { S.sortMode = e.target.value; renderPending(); });
    on('#flowSearch', 'input', function (e) { S.flowSearch = e.target.value; renderFlow(); });
    on('#flowOnlyCurrent', 'change', function (e) { S.flowOnlyCurrent = e.target.checked; renderFlow(); });
    on('#flowContext', 'change', function (e) { S.flowContext = e.target.checked; renderFlow(); });
    on('#tabFlow', 'click', function () {
      S.flowTab = 'flow';
      var t1 = $('#tabFlow'), t2 = $('#tabOriginal');
      if (t1) t1.classList.add('active');
      if (t2) t2.classList.remove('active');
      renderFlow();
    });
    on('#tabOriginal', 'click', function () {
      S.flowTab = 'original';
      var t1 = $('#tabFlow'), t2 = $('#tabOriginal');
      if (t1) t1.classList.remove('active');
      if (t2) t2.classList.add('active');
      renderFlow();
    });
    on('#btnResultCopy', 'click', function () { if (!S.result.trim()) { toast('整理结果为空，请先点击生成整理文本', true); return; } copyText(S.result); });
    on('#btnResultTXT', 'click', function () { if (!S.result.trim()) { toast('整理结果为空，请先点击生成整理文本', true); return; } downloadText('会议整理文本.txt', S.result, true); toast('已导出 TXT 文件'); });
    on('#btnResultDOCX', 'click', function () { if (!S.result.trim()) { toast('整理结果为空，请先点击生成整理文本', true); return; } download('会议整理文本.docx', new Blob([Docx.buildDocxBytes(S.result)], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' })); toast('已成功生成并下载排版规范的 DOCX 文档'); });
    on('#btnResultReport', 'click', function () {
      var rep = Logic.buildReport({ transcript: S.transcript, speakers: S.speakers, rules: S.rules }, { text: S.result || '' });
      downloadText('说话人匹配报告.txt', rep, true);
      toast('已导出匹配报告');
    });
    // 二次确认弹窗
    on('#reClose', 'click', closeReModal);
    on('#reCancel', 'click', closeReModal);
    on('#reConfirm', 'click', applyReModal);
    on('#reSelectAll', 'click', function () {
      if (!reDraft) return;
      $$('#reList input[data-field="enabled"]').forEach(function (cb) { reDraft[cb.getAttribute('data-key')].enabled = true; cb.checked = true; });
      renderReStats();
    });
    on('#reDeselectAll', 'click', function () {
      if (!reDraft) return;
      $$('#reList input[data-field="enabled"]').forEach(function (cb) { reDraft[cb.getAttribute('data-key')].enabled = false; cb.checked = false; });
      renderReStats();
    });
    on('#reFilter', 'change', function (e) { S.reFilterMin = parseInt(e.target.value, 10) || 0; renderReModal(); });
    on('#reSearch', 'input', function (e) { S.reSearch = e.target.value; renderReModal(); });
    var reModal = $('#reModal');
    if (reModal) reModal.addEventListener('click', function (e) { if (e.target === reModal) closeReModal(); });
    // 帮助弹窗
    on('#btnHelp', 'click', function () { var h = $('#helpModal'); if (h) h.style.display = 'flex'; });
    on('#helpClose', 'click', function () { var h = $('#helpModal'); if (h) h.style.display = 'none'; });
    var helpModal = $('#helpModal');
    if (helpModal) helpModal.addEventListener('click', function (e) { if (e.target === helpModal) helpModal.style.display = 'none'; });
    // 字号与回顶
    on('#fontDown', 'click', function () { applyFontSize(Math.max(13, S.fontSize - 1)); });
    on('#fontUp', 'click', function () { applyFontSize(Math.min(19, S.fontSize + 1)); });
    on('#fontSizeLabel', 'click', function () { applyFontSize(15); });
    on('#btnTop', 'click', function () { window.scrollTo({ top: 0, behavior: 'smooth' }); });
    // 快捷键
    document.addEventListener('keydown', function (e) {
      try {
        var reM = $('#reModal'), heM = $('#helpModal');
        if ((reM && reM.style.display === 'flex') || (heM && heM.style.display === 'flex')) return;
        var mod = e.ctrlKey || e.metaKey;
        var typing = e.target && (e.target.tagName === 'INPUT' || e.target.tagName === 'TEXTAREA' || e.target.tagName === 'SELECT' || e.target.isContentEditable);
        if (mod && e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); extractSpeakers(); }
        else if (mod && e.key === 'Enter' && e.shiftKey) { e.preventDefault(); generate(); }
        else if (!mod && !typing) {
          if (e.key === '[') { e.preventDefault(); moveUnmatched(-1); }
          else if (e.key === ']') { e.preventDefault(); moveUnmatched(1); }
        }
      } catch (err) {}
    });
  }
  function init() {
    loadState();
    var ta = $('#transcriptInput');
    if (ta) ta.value = S.transcript;
    bindEvents();
    applyFontSize(S.fontSize);
    applyCardsCollapsed();
    renderAll();
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
