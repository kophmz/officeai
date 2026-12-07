/* 对话页。传输层只有一种：WebMessage（上行 postMessage、下行 message 事件）。
 *
 * AI 面板的界面结构：
 *   顶部＝牌子 + 三颗按钮（移到另一侧 / 新对话 / 收起）；
 *   消息＝用户灰药丸、AI 平铺正文；AI 那条里依次是「步骤组 / 思考中 / 正文 / token 用量」；
 *   底部＝输入卡（模型 chip + 会话累计用量 + ＋ / ⋯ / 发送）。
 *
 * 文案**全中文写死**：这个面板没有多语言，也不打算有。少一层 i18n，
 * 少一处"某个 key 忘了翻译就在界面上冒出英文"。
 */
(function () {
  'use strict';

  /* ── 全部界面文案（写死中文） ── */

  var T = {
    working: '处理中…',                     // 步骤组运行中的标签
    worked: function (n) { return '已完成 · ' + n + ' 个步骤'; },
    thinking: '思考中…',                    // 还没出第一步时的指示器
    runUsage: '本回复 token 用量',
    sessionUsage: '本次会话累计用量',
    newChat: '新对话',
    moveLeft: '移到左侧',
    moveRight: '移到右侧',
    moveUnsupported: '这个宿主不支持换侧',
    collapse: '收起 AI 面板',
    emptyTitle: '向 AI 询问这个工作簿',
    emptyBody: '描述想要的修改，或询问数据。',
    emptyBuildTitle: '让 AI 帮你从零建表',
    emptyBuildBody: '描述想要的表格、数据或图表，AI 直接生成。',
    emptyWordTitle: '向 AI 询问这份文档',
    emptyWordBody: '描述想要的修改，或询问文字内容。',
    historySep: '—— 以上是历史对话 ——',
    undelivered: '未发送成功',
    retry: '重试',

    /* 启动行为（ADR-064）：默认不弹面板，用户点了开关才在下次打开 Office 时自动显示。 */
    autoOpen: '打开 Office 时自动显示面板',
    autoOpenOn: '开',
    autoOpenOff: '关',

    /* 「已应用 N 项修改 [撤销]」——ai-auto-applied。
     * 文案刻意**不写"等同于 Ctrl+Z"**：Excel 的 COM 没有 mergeUndoGroup，整批只存在
     * journal 里，按 Ctrl+Z 只会退最后一格。（Word 侧整批是一个撤销单元，Ctrl+Z 确实能
     * 整批退——但两个宿主共用这份文案，取两者的公共真话。） */
    applied: function (n) { return '已应用 ' + n + ' 项修改'; },
    appliedOver: function (n) { return '，其中 ' + n + ' 项覆盖了原有内容'; },
    appliedTooBig: '改动范围太大，撤销记录没存全',
    appliedNoUndo: '改动以修订形式落下，用「接受/拒绝修订」决定去留',
    undo: '撤销',
    undoing: '撤销中…',
    undoTitle: '撤销这次 AI 写的改动',
    undone: function (n) { return '已撤销 ' + n + ' 批修改'; },
    undoFailed: '撤销没成功，改动还在',
    /* 撤销被拒时把原因说出来：Word 宿主撤销会因为「文档改完之后又被编辑过」拒绝，
     * 只写"没成功"用户只会再点一次。 */
    undoFailedWhy: function (why) { return '撤销没成功：' + why; },

    /* 消息工具栏（ADR-054）：ai-msg-toolbar，挂在 AI 气泡下方。
     * 复制与重新生成是纯界面动作；回滚要宿主配合，所以它的按钮只在**有回退点**时出现——
     * 挂一个点不动的按钮比不挂更糟。 */
    copyReply: '复制',
    copied: '已复制',
    copyFailed: '复制失败',
    regen: '重新生成',
    regenTip: '按同一句要求、同样的选区与附件再答一次',
    rollback: '回滚',
    rollbackTip: '把文档退到这条消息之前（这一轮的改动一起退）',
    rollingBack: '回滚中…',
    rolledBack: '已回滚到这一轮之前',
    rollbackFailed: function (why) { return '回滚没成功：' + why; },

    /* .ai-partial-card：答复被截断、且这一轮已经有改动落盘时，
       让用户决定「采用这部分 / 放弃」。N 取 applied_ops 真值，不是编出来的「块数」。 */
    partialTitle: '生成中断',
    partialBody: function (n) { return '已收到 ' + n + ' 项改动，生成中断了。采用这部分，还是放弃？'; },
    partialAdopt: '采用',
    partialDiscard: '放弃',
    partialAdopted: '已保留这部分改动',

    /* 选区快捷入口：Word 润色/精简/扩写，Excel 分析/校验。
       点一下就按**当前选区**发一条预设指令（没有浮层，挂在选区 chip 下方）。 */
    presetPolish: '润色这段文字',
    presetShorten: '精简这段文字',
    presetExpand: '扩写这段内容',
    presetAnalyze: '分析这块数据',
    presetValidate: '校验这块数据',
    presetTip: '按当前选区发一条预设指令',

    /* 选区 chip / 附件 chip（ADR-051）。宿主只回事实（a1、表头名、字数、文件元信息），
     * 中文全部写死在这张表里——两个宿主共用一份页面，不许在 C# 那边各拼一句。 */
    scopeRange: function (a1) { return '已选中 ' + a1; },
    scopeColumn: function (name) { return '已选中「' + name + '」这一列'; },
    scopeColumns: function (names) { return '已选中这 ' + names.length + ' 列：' + names.join('、'); },
    scopeWords: function (n) { return '已选中 ' + n + ' 字'; },
    scopeTip: '这轮只针对选中的范围提问',
    scopeLockedTip: '这轮已按这个范围发出，中途改选区不会影响它',
    scopeClear: '不再限定范围，对整份文件提问',
    scopePreviewTip: '点开看选中的文字',
    scopeClampedTip: '点的是整行/整列，已按数据区收窄',
    attachmentSize: function (n) { return n + ' 字符'; },
    attachmentRemove: '移除这个附件（模型也不会再看到它）',
    attachmentTip: '内容由模型分页读，不会一次塞进对话',

    /* 编辑队列（ADR-052，只有 Word 有）。宿主只回 qid / 段号 / 原文摘录 / 是否失效，
     * 中文全在这张表里；合并指令的模型话术在 Core/Prompts.cs，两边不共用文案。 */
    queueTitle: function (n, max) { return '待发送的修改 · ' + n + '/' + max; },
    queueSend: function (n) { return n ? '发送 ' + n + ' 条修改' : '没有可发送的修改'; },
    queueAdd: '加入队列',
    queueAddTip: '圈一段、写一句要求，攒够了一起发给 AI',
    queueAddPlaceholder: '这段要怎么改？',
    queueAddOk: '加入',
    queueAddCancel: '取消',
    queueExpand: '展开',
    queueCollapse: '收起',
    queueClear: '清空队列',
    queueDead: '原文已被删除',
    queueDeadTip: '锚点覆盖的文字已经不在文档里了，这一条不能发送',
    queueJump: '跳回原文',
    queueRemove: '删掉这一条',
    queueParagraph: function (p) { return p ? '第 ' + p + ' 段' : '段号未知'; },
    queueInstructionTip: '改这一处要做什么（失焦即保存）',
    queueBatch: function (n) { return '批量修改 ' + n + ' 处'; },
    queueSending: '发送中…',

    /* 修订（ADR-053，只有 Word 有）。宿主只回 kind（insert / delete / format / other）、
     * 段落号、文本摘录与条数；中文与配色全部在这张表里，别在 C# 那边拼中文。
     * 条数报的是**文档里挂着的全部修订**，不是这一轮写的——两者在界面上要能分得开。 */
    revTitle: function (n) { return '修订 · 共 ' + n + ' 处'; },
    revAllTip: '把文档里所有修订一次性处理掉',
    revAcceptAll: '全部接受',
    revRejectAll: '全部拒绝',
    revExpand: '展开逐条',
    revCollapse: '收起',
    revAccept: '接受',
    revReject: '拒绝',
    revDeciding: '处理中…',
    /* 多选 + 按作者批量决定 */
    revSelected: '选中项',
    revByAuthor: '该作者',
    revAuthorAny: '全部作者',
    revSelectTip: '勾选多条一起决定（决定前宿主会逐条重验）',
    revTruncated: function (shown, total) { return '只显示前 ' + shown + ' 处（共 ' + total + ' 处）'; },
    revParagraph: function (p) { return p ? '第 ' + p + ' 段' : ''; },
    revKindInsert: '插入',
    revKindDelete: '删除',
    revKindFormat: '格式',
    revKindOther: '其他',
    revSwitchOn: '修订：开',
    revSwitchOff: '修订：关',
    revSwitchTipOn: 'AI 的改动正在落成修订，你之后逐条接受或拒绝',
    revSwitchTipOff: '点开：AI 的改动落成修订，改完你逐条定去留',
    revStale: '这条修订已经变了，列表已刷新',
    revFailed: '修订操作没成功'
  };

  /* ── DOM ── */
  var logEl = document.getElementById('messages');
  var skillInputEl = document.getElementById('skill-input');
  var composerHeaderEl = document.getElementById('composer-header');
  var revisionBarEl = document.getElementById('revision-bar');
  var revTrackEl = document.getElementById('btn-rev-track');
  var revTrackLabelEl = document.getElementById('rev-track-label');

  /* 答复里的位置引用是**用户点才跳**，模型跑的时候不抢选区。
   * 用事件委托：气泡是动态生成的，逐个绑监听既慢又容易漏。 */
  logEl.addEventListener('click', function (e) {
    if (!window.OaRender) return;

    var link = window.OaRender.navOf(e.target);
    if (!link) return;

    e.preventDefault();

    var address = link.getAttribute('data-nav');
    if (address) post({ type: 'goto', address: address });
  });
  var inputEl = document.getElementById('intent');
  var sendEl = document.getElementById('btn-send');

  var chipEl = document.getElementById('btn-model');
  var modelNameEl = document.getElementById('model-name');
  var dotEl = document.getElementById('status-dot');
  var sessionUsageEl = document.getElementById('session-usage');

  var moveSideEl = document.getElementById('btn-move-side');
  var newChatEl = document.getElementById('btn-new-chat');
  var collapseEl = document.getElementById('btn-collapse');

  var menuEl = document.getElementById('menu');
  var menuInfoEl = document.getElementById('menu-info');
  var menuBtnEl = document.getElementById('btn-menu');

  /* 启动行为开关（ADR-064）：状态只有一个来源——宿主读回 users/pane-layout.json 的 auto_open。 */
  var autoOpenBtnEl = document.getElementById('btn-auto-open');
  var autoOpenStateEl = document.getElementById('auto-open-state');
  var autoOpenOn = false;

  var popEl = document.getElementById('model-pop');
  var popVendorEl = document.getElementById('model-vendor');
  var popListEl = document.getElementById('model-list');

  var plusBtnEl = document.getElementById('btn-plus');
  var plusMenuEl = document.getElementById('plus-menu');
  var fileInputEl = document.getElementById('file-input');
  var skillPanelEl = document.getElementById('skill-panel');

  var modalEl = document.getElementById('model-modal');
  var cfgSupplier = document.getElementById('cfg-supplier');
  var cfgSupNote = document.getElementById('cfg-sup-note');
  var cfgKey = document.getElementById('cfg-key');
  var cfgKeyHint = document.getElementById('cfg-key-hint');
  var cfgModel = document.getElementById('cfg-model');
  var cfgModelHint = document.getElementById('cfg-model-hint');
  var cfgModelPanel = document.getElementById('cfg-model-panel');
  var cfgBase = document.getElementById('cfg-base');
  var cfgMax = document.getElementById('cfg-max');
  var cfgExtra = document.getElementById('cfg-extra');
  var cfgFile = document.getElementById('cfg-file');
  var cfgStatus = document.getElementById('cfg-status');
  var cfgDoc = document.getElementById('cfg-doc');
  var btnTestConn = document.getElementById('btn-test-conn');
  var btnSaveCfg = document.getElementById('btn-save-cfg');

  /* 供应商 → 官方文档。拿不到链接就不给链接，别塞一个假的进去。 */
  var SUPPLIER_DOC = {
    deepseek: 'https://api-docs.deepseek.com/',
    dashscope: 'https://help.aliyun.com/zh/model-studio/',
    zhipu: 'https://docs.bigmodel.cn/',
    hunyuan: 'https://cloud.tencent.com/document/product/1729',
    minimax: 'https://www.minimaxi.com/document',
    kimi: 'https://platform.moonshot.cn/docs'
  };

  /* ── 状态 ── */
  var busy = false;

  /* 上次渲染的历史签名。面板每次打开都会拉一遍历史，内容没变就不重建（见 case 'history'）。 */
  var lastTurnsSignature = '';
  var connected = false;

  /* 正在跑的那条 AI 消息。步骤是"边跑边推"的，必须有个句柄接住，
   * 否则后到的 running 事件画到一半就找不到落点。 */
  var pending = null;

  /* 最近一条用户消息。整轮失败、而且一步工具都没跑出去时，要在它下面标「未发送成功」——
   * 那句话根本没到模型手上，用户却看到气泡稳稳停在那儿，会以为 AI 装没看见。 */
  var lastUserEl = null;
  var lastUserText = '';

  /* 「重新生成」要复用的是**发出那一刻**的选区与附件（ADR-054）。
   * 回调里带 retryScope：用户点重新生成时多半已经
   * 换了选区，重读当前选区会把答案引到另一段文字上。 */
  var lastSentScope = null;
  var lastSentAttachments = [];

  /* 正在回滚的那颗按钮：宿主回包之后要把它改成结果态。 */
  var pendingRollback = null;
  /* 截断 + 本轮已写批时的「采用 / 放弃」卡片状态。 */
  var activePartial = null;

  /* 会话累计用量。只有供应商真的报了数才有值——**null ≠ 0**，没报就不显示 chip。 */
  var sessionTokens = { input: null, output: null };

  /* 面板停在哪一侧（宿主握手时告诉我们），决定两枚按钮箭头朝哪边。 */
  var paneSide = 'right';

  /* 这个宿主能不能换侧。Word 的 Ctrl+D 面板只有右停靠，设 left 会被静默忽略
   * （真机实测：`move_pane` 每次回 unsupported），所以它在握手时就告诉我们 false，
   * 那颗按钮**根本不出现**——不做一个点了只会报错的按钮。 */
  var paneSideMovable = true;
  var paneSideWarned = false;

  /* 选区 chip / 附件 chip（ADR-051）：
   * scope 是宿主最近一次报的**事实**，不含中文；跑模型时用发出那一刻的 scopeFrozen，
   * 用户中途改选区不会把屏幕上的 chip 带走。附件数组与落盘清单一一对应，
   * × 发 attach_remove 让宿主真删——界面不显示、模型却还能读到是最糟的一种"成功"。 */
  var scope = null;
  var scopeFrozen = null;
  var scopeDismissedKey = null;
  var scopePreviewOpen = false;
  var attachments = [];

  /* 编辑队列（ADR-052，Word 专用）：
   * queue 是宿主刚读回的锚点状态，页面不自己判断"还活不活"；
   * ≥4 条自动折叠一次（之后用户手动展开/收起不再被轮询覆盖）；
   * 输入中的指令草稿放在 queueDraft，轮询重绘时不能把它和焦点一起弄丢。 */
  var queue = { items: [], count: 0, max: 10, sendable: 0 };
  var queueExpanded = true;
  var queueAutoCollapsed = false;
  var queueComposing = false;
  var queueDraft = '';
  var queueSending = false;

  /* 修订（ADR-053）。track 是**文档级** TrackRevisions 的真值，不是页面的偏好设置：
   * 用户可能在 Word 自己的审阅选项卡里开了，这里必须跟着变。 */
  var revisions = { track: false, total: 0, items: [], truncated: false, max: 50 };
  var revExpanded = false;
  var revBusy = false;
  var revSelected = [];      // 勾选的修订 index（列表一刷新就清，索引会前移）
  var revAuthor = '';        // 按作者决定时选中的作者
  var revTrackBusy = false;

  var catalog = { suppliers: [], supplier: '', supplier_name: '', model: '' };
  var cfgDraft = { supplier: '', models: [] };
  var skillsLoaded = false;

  var params = new URLSearchParams(location.search);
  var autotestQueue = (params.get('autotest') || '').split('|').filter(Boolean);
  var autotestIndex = 0;
  var autotestCalls = 0;

  /* ── 基础 ── */

  function post(message) {
    if (window.chrome && window.chrome.webview) window.chrome.webview.postMessage(message);
  }

  function atBottom() {
    return logEl.scrollHeight - logEl.scrollTop - logEl.clientHeight < 60;
  }

  function scrollToBottom() {
    logEl.scrollTop = logEl.scrollHeight;
  }

  function el(tag, cls) {
    var node = document.createElement(tag);
    if (cls) node.className = cls;
    return node;
  }

  /* 答复正文：优先走 render.js（先整体转义，只把 [文本](sheetnav://地址) 换成可点元素）。
   * 拿不到就退回 textContent——宁可没链接，也不许把表格里的 < > 当标签解析。 */
  function renderText(node, text) {
    if (window.OaRender) node.innerHTML = window.OaRender.render(text);
    else node.textContent = text;
  }

  /** 一条消息 = .msg（对齐）> .bubble（气泡），与原版 CSS 的层级一致。 */
  /* 历史时间：今天 → "今天 14:32"，昨天 → "昨天 14:32"，更早 → "11月8日 14:32"。
     ts 是宿主写的 UTC ISO，这里转本地时区——用户看到的是自己的钟点。 */
  function formatTime(iso, withYear) {
    var d = new Date(iso);
    if (isNaN(d.getTime())) return '';

    var pad = function (n) { return (n < 10 ? '0' : '') + n; };
    var hm = pad(d.getHours()) + ':' + pad(d.getMinutes());
    var startOfDay = function (x) { return new Date(x.getFullYear(), x.getMonth(), x.getDate()).getTime(); };
    var days = Math.round((startOfDay(new Date()) - startOfDay(d)) / 86400000);

    if (days <= 0) return '今天 ' + hm;
    if (days === 1) return '昨天 ' + hm;
    return (d.getMonth() + 1) + '月' + d.getDate() + '日 ' + hm + (withYear ? ' ' + d.getFullYear() : '');
  }

  /** 用户消息 = 灰药丸；历史里的 AI 消息 = 平铺正文（历史只存文字，没有步骤可点）。 */
  function bubble(role, text, ts, historic) {
    var wrap = document.createElement('div');
    wrap.className = 'msg ' + role + (historic ? ' historic' : '');
    /* 悬停能看到完整时间：气泡上不排时间（每条都排太吵），但要有地方查得到 */
    if (ts) wrap.title = formatTime(ts, true);

    var body = document.createElement('div');
    body.className = 'bubble';
    renderText(body, text || '');

    wrap.appendChild(body);
    logEl.appendChild(wrap);
    scrollToBottom();
    refreshChrome();
    return wrap;
  }

  function meta(text, cls) {
    var el = document.createElement('div');
    el.className = 'meta' + (cls ? ' ' + cls : '');
    el.textContent = text;
    logEl.appendChild(el);
    if (atBottom()) scrollToBottom();
    return el;
  }

  // 宿主不同，空态的说法得不一样：Word 里没有"工作表"这回事。
  var hostName = 'excel';

  function showEmpty() {
    var box = el('div', 'empty');
    var title = el('div', 'empty-title');
    var body = el('div', 'empty-body');

    if (hostName === 'word') {
      title.textContent = T.emptyWordTitle;
      body.textContent = T.emptyWordBody;
    } else {
      title.textContent = T.emptyTitle;
      body.textContent = T.emptyBody;
    }

    box.append(title, body);
    logEl.appendChild(box);
  }

  /* ── token 用量 ── */

  /* 1234 → "1.2k"，1234567 → "1.2M"，整数末尾的 .0 去掉；更小就原样（formatTokenCount）。 */
  function formatTokens(n) {
    if (n >= 1000000) return (n / 1000000).toFixed(1).replace(/\.0$/, '') + 'M';
    if (n >= 1000) return (n / 1000).toFixed(1).replace(/\.0$/, '') + 'k';
    return String(n);
  }

  function usageText(input, output) {
    var parts = [];
    if (typeof input === 'number') parts.push('↑' + formatTokens(input));
    if (typeof output === 'number') parts.push('↓' + formatTokens(output));
    return parts.join(' ');
  }

  /** 用量 chip：一条回复挂一枚（无常量），会话累计挂 Σ 前缀。**没数就不画**，不显示假的 0。 */
  function usageChip(input, output, session) {
    var text = usageText(input, output);
    if (!text) return null;

    var chip = el('span', 'ai-usage-chip');
    chip.textContent = (session ? 'Σ ' : '') + text;
    chip.title = session ? T.sessionUsage : T.runUsage;
    return chip;
  }

  /** 把这一轮的用量并进会话累计，并刷新输入卡上那枚 Σ chip。 */
  function renderSessionUsage() {
    var text = usageText(sessionTokens.input, sessionTokens.output);

    if (text) {
      sessionUsageEl.textContent = 'Σ ' + text;
      sessionUsageEl.title = T.sessionUsage;
      sessionUsageEl.classList.remove('hidden');
    } else {
      sessionUsageEl.textContent = '';
      sessionUsageEl.classList.add('hidden');
    }
  }

  /* ── 消息工具栏：复制 / 重新生成 / 回滚（ADR-054）──────────────────────
   * `.ai-msg-toolbar`：AI 气泡下方一排静默按钮。
   * 三条纪律：
   *  · 复制与重新生成是纯界面动作，不需要宿主同意；
   *  · **回滚只在有回退点时出现**——挂一个点不动的按钮比不挂更糟；
   *  · 重新生成只用发出那一刻的选区与附件快照，绝不重读当前选区。 */

  var SVG_NS = 'http://www.w3.org/2000/svg';

  function icon(paths, size) {
    var svg = document.createElementNS(SVG_NS, 'svg');
    svg.setAttribute('width', size || 14);
    svg.setAttribute('height', size || 14);
    svg.setAttribute('viewBox', '0 0 24 24');
    svg.setAttribute('fill', 'none');
    svg.setAttribute('stroke', 'currentColor');
    svg.setAttribute('stroke-width', '1.6');
    svg.setAttribute('stroke-linecap', 'round');
    svg.setAttribute('stroke-linejoin', 'round');
    svg.setAttribute('aria-hidden', 'true');

    paths.forEach(function (d) {
      var p = document.createElementNS(SVG_NS, 'path');
      p.setAttribute('d', d);
      svg.appendChild(p);
    });

    return svg;
  }

  var ICON_COPY = ['M9 9h10v10H9z', 'M15 9V5H5v10h4'];
  var ICON_CHECK = ['M5 12.5l4.5 4.5L19 7.5'];
  var ICON_REGEN = [
    'M4 9a8 8 0 0 1 13.5-2.5', 'M20 4v4.5h-4.5',
    'M20 15a8 8 0 0 1-13.5 2.5', 'M4 20v-4.5h4.5'
  ];
  var ICON_ROLLBACK = [
    'M6 5 3 7.8l3 2.9',
    'M4.2 7.8h9.6a5.2 5.2 0 0 1 0 10.4H8.6'
  ];

  /** 复制正文。WebView2 里 clipboard 要手势 + 安全上下文，拿不到就让宿主编（它一定能写）。 */
  function copyText(text, btn) {
    var done = function () {
      btn.replaceChildren(icon(ICON_CHECK));
      btn.title = T.copied;
      btn.setAttribute('aria-label', T.copied);
      setTimeout(function () {
        btn.replaceChildren(icon(ICON_COPY));
        btn.title = T.copyReply;
        btn.setAttribute('aria-label', T.copyReply);
      }, 1200);
    };

    var viaHost = function () {
      post({ type: 'copy', text: text });
      done();
    };

    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(done, viaHost);
    } else {
      viaHost();
    }
  }

  /**
   * 工具栏。`opts.regen` 是函数（点重新生成要做什么），`opts.rollback` 是回退点。
   * 一个按钮都没有就返回 null，不往 DOM 里插空壳。
   */
  function buildToolbar(text, opts) {
    var bar = el('div', 'ai-msg-toolbar');
    opts = opts || {};

    if (text) {
      var copy = el('button', 'ai-msg-tool-btn');
      copy.type = 'button';
      copy.title = T.copyReply;
      copy.setAttribute('aria-label', T.copyReply);
      copy.appendChild(icon(ICON_COPY));
      copy.addEventListener('click', function () { copyText(text, copy); });
      bar.appendChild(copy);
    }

    if (opts.regen) {
      var regen = el('button', 'ai-msg-tool-btn');
      regen.type = 'button';
      regen.title = T.regenTip;
      regen.setAttribute('aria-label', T.regen);
      regen.appendChild(icon(ICON_REGEN, 15));
      regen.addEventListener('click', function () {
        if (busy) return;
        opts.regen();
      });
      bar.appendChild(regen);
    }

    if (opts.rollback) {
      bar.appendChild(el('span', 'ai-rollback-sep'));
      bar.appendChild(buildRollbackButton(opts.rollback));
    }

    return bar.children.length ? bar : null;
  }

  function buildRollbackButton(point) {
    var btn = el('button', 'ai-rollback-btn');
    btn.type = 'button';
    btn.title = T.rollbackTip;
    btn.dataset.turn = String(point.turn);
    btn.appendChild(icon(ICON_ROLLBACK, 15));

    var label = el('span', 'ai-rollback-label');
    label.textContent = T.rollback;
    btn.appendChild(label);

    btn.addEventListener('click', function () {
      if (btn.disabled) return;
      btn.disabled = true;
      label.textContent = T.rollingBack;
      pendingRollback = { btn: btn, turn: point.turn };
      post({ type: 'rollback', turn: point.turn });
    });

    return btn;
  }

  /** 宿主回包：成功就换成已回滚态并把这一点及之后的按钮全摘掉（那些是"被丢掉的未来"）。 */
  function settleRollback(message) {
    var box = pendingRollback;
    pendingRollback = null;
    if (!box) return;

    var label = box.btn.querySelector('.ai-rollback-label');

    if (message.ok) {
      box.btn.classList.add('is-done');
      if (label) label.textContent = T.rolledBack;
      box.btn.disabled = true;
      dropRollbacksFrom(box.turn + 1);
      // 按钮自己就变成了「已回滚到这一轮之前」，再往消息区补一句就是重复
      return;
    }

    box.btn.disabled = false;
    if (label) label.textContent = T.rollback;

    var why = (message.skipped && message.skipped[0] && message.skipped[0].message)
      || message.message || T.undoFailed;
    box.btn.title = T.rollbackFailed(why);
    meta(T.rollbackFailed(clipReason(why, 60)), 'warn');
  }

  /** 回滚之后，这个点及之后的回退点都不再成立（宿主已经 DropFrom，界面跟着收）。 */
  function dropRollbacksFrom(turn) {
    var buttons = logEl.querySelectorAll('.ai-rollback-btn');
    Array.prototype.forEach.call(buttons, function (btn) {
      var at = Number(btn.dataset.turn);
      if (!isFinite(at) || at < turn) return;
      var bar = btn.parentNode;
      var sep = btn.previousSibling;
      if (sep && sep.classList && sep.classList.contains('ai-rollback-sep')) sep.remove();
      btn.remove();
      if (bar && bar.childNodes.length === 0) bar.remove();
    });
  }

  function addSessionUsage(input, output) {    if (typeof input === 'number') sessionTokens.input = (sessionTokens.input || 0) + input;
    if (typeof output === 'number') sessionTokens.output = (sessionTokens.output || 0) + output;
    renderSessionUsage();
  }

  /* ── 「已应用 N 项修改 [撤销]」 ── */

  /* 正在等回执的那条（点一下到宿主回包之间用户可能又点了别的）。
   * 撤销是**直接调工具**、不经模型：走模型要重发整段对话，还可能"顺手"再改点别的。 */
  var pendingUndo = null;

  function buildApplied(message) {
    var box = el('div', 'ai-auto-applied');

    var label = el('span', 'ai-auto-applied-text');
    var count = message.applied_ops || 0;
    var over = message.overwrote || 0;
    label.textContent = T.applied(count) + (over > 0 ? T.appliedOver(over) : '');
    box.appendChild(label);

    /* 快照被截断（超大区域）：这批撤不回来。挂一个点了没用的按钮，
     * 比不挂更糟——用户会以为按一下就能退。 */
    if (message.undo_truncated) {
      var tooBig = el('span', 'ai-applied-note');
      tooBig.textContent = T.appliedTooBig;
      box.appendChild(tooBig);
      return box;
    }

    var ids = message.write_batches || [];
    if (!ids.length) {
      var noUndo = el('span', 'ai-applied-note');
      noUndo.textContent = T.appliedNoUndo;
      box.appendChild(noUndo);
      return box;
    }

    var btn = el('button', 'ai-undo-btn');
    btn.type = 'button';
    btn.textContent = T.undo;
    btn.title = T.undoTitle;
    btn.addEventListener('click', function () {
      if (btn.disabled) return;
      btn.disabled = true;
      btn.textContent = T.undoing;
      pendingUndo = box;
      post({ type: 'undo', ids: ids });
    });

    box.appendChild(btn);
    return box;
  }

  /** 撤完把这条改成结果态。失败的把按钮放回去——用户还能再试一次。 */
  function settleUndo(message) {
    var box = pendingUndo;
    pendingUndo = null;
    if (!box) return;

    var btn = box.querySelector('.ai-undo-btn');
    var label = box.querySelector('.ai-auto-applied-text');

    if (message.ok) {
      box.classList.add('undone');
      if (label) label.textContent = T.undone(message.undone || 0);
      if (btn) btn.remove();
      return;
    }

    if (btn) {
      btn.disabled = false;
      btn.textContent = T.undo;
    }

    if (label) {
      /* 宿主会把拒绝理由放在 skipped[].message（如「文档改完之后又被编辑过」）。
       * 一条气泡里放不下整句，截 48 字（按标点收口），原文进 title。 */
      var why = (message.skipped && message.skipped.length && message.skipped[0].message) || '';
      if (why) {
        label.textContent = T.undoFailedWhy(clipReason(why, 48));
        label.title = why;
      } else {
        label.textContent = T.undoFailed;
      }
    }
  }

  /* 截断按标点收口：48 字里最后一个「，。）」之后断，别留「…改动一…」这种半句话。
     断点太靠前（不到一半）就老老实实硬截——半句话总比一句残缺的"理由"好认。 */
  function clipReason(text, max) {
    if (text.length <= max) return text;

    var head = text.slice(0, max);
    var cut = -1;
    for (var i = 0; i < head.length; i++) {
      if ('，。；）】'.indexOf(head.charAt(i)) >= 0) cut = i;
    }
    return (cut > max / 2 ? head.slice(0, cut + 1) : head) + '…';
  }

  /* ── 步骤（工具轨迹） ── */

  /* 三枚图标 StepIcon：沙漏（跑着，会翻）、圆圈勾（成了）、圆圈叉（败了）。
     14px 装进 20 的槽，描边 1.6。 */
  var STEP_ICONS = {
    running: '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M6.5 3.5h11M6.5 20.5h11M8 3.5v3.2c0 2.6 4 4.2 4 5.3 0 1.1 4 2.7 4 5.3v3.2M16 3.5v3.2c0 2.6-4 4.2-4 5.3 0 1.1-4 2.7-4 5.3v3.2"/></svg>',
    done: '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="9"/><path d="m8.5 12.4 2.4 2.4 4.6-5"/></svg>',
    error: '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="9"/><path d="m9.2 9.2 5.6 5.6M14.8 9.2l-5.6 5.6"/></svg>'
  };

  /** 「思考中…」：前 1.2s 只有两枚呼吸圆点，之后换成扫光标签，3s 起带秒数。 */
  function buildTyping() {
    var root = el('span', 'ai-typing');
    root.setAttribute('role', 'status');
    root.setAttribute('aria-label', T.thinking);

    var dots = el('span', 'ai-typing-dots');
    var slot1 = el('span', 'ai-typing-dot-slot');
    slot1.appendChild(el('span', 'ai-typing-dot-grow'));
    var slot2 = el('span', 'ai-typing-dot-slot');
    slot2.appendChild(el('span', 'ai-typing-dot-shrink'));
    dots.append(slot1, slot2);
    root.appendChild(dots);

    var label = el('span', 'ai-typing-label');
    label.textContent = T.thinking;
    var elapsed = el('span', 'ai-typing-elapsed');

    var startedAt = Date.now();
    var phase = setTimeout(function () {
      if (dots.parentNode) dots.remove();
      if (!label.parentNode) root.appendChild(label);
    }, 1200);

    var timer = setInterval(function () {
      var seconds = Math.round((Date.now() - startedAt) / 1000);
      if (seconds < 3) return;
      elapsed.textContent = ' · ' + seconds + 's';
      if (!elapsed.parentNode) label.appendChild(elapsed);
    }, 500);

    return {
      el: root,
      stop: function () {
        clearTimeout(phase);
        clearInterval(timer);
        if (root.parentNode) root.remove();
      }
    };
  }

  /** 一条步骤行：图标 + 标题（+ 参数摘要）+ 可展开的结果。 */
  function buildStepRow(step) {
    var row = el('div', 'ai-step-row');

    var icon = el('span', 'ai-step-icon ' + (step.status || 'done'));
    icon.innerHTML = STEP_ICONS[step.status] || STEP_ICONS.done;

    var content = el('div', 'ai-step-content');

    var title = el('button', 'ai-step-title');
    title.type = 'button';
    title.title = step.tool || '';
    title.appendChild(document.createTextNode(step.title || step.tool || '步骤'));

    if (step.args) {
      var args = el('span', 'ai-step-args');
      args.textContent = step.args;
      title.appendChild(args);
    }

    var detail = el('div', 'ai-step-detail hidden');
    var output = el('div', 'ai-tool-output');
    var pre = el('div', 'ai-tool-output-pre');
    output.appendChild(pre);
    detail.appendChild(output);

    content.append(title, detail);
    row.append(icon, content);

    var entry = { row: row, icon: icon, title: title, detail: detail, pre: pre, hasOutput: false };

    /* 只有"有结果可看"的行才点得开——空行点开是张空白卡片，比不能点更让人困惑。 */
    title.addEventListener('click', function () {
      if (!entry.hasOutput) return;
      var open = !detail.classList.contains('hidden');
      detail.classList.toggle('hidden', open);
      title.setAttribute('aria-expanded', open ? 'false' : 'true');
    });

    return entry;
  }

  /* ── 一条 AI 消息的生命周期 ── */

  /** 开一条 AI 消息：步骤组（先藏着）+ 思考中 + 正文位。 */
  function beginAssistant() {
    var wrap = el('div', 'msg assistant');
    var bubbleEl = el('div', 'bubble');

    var group = el('div', 'ai-work-group hidden');
    var summary = el('button', 'ai-work-group-summary');
    summary.type = 'button';
    summary.setAttribute('aria-expanded', 'true');

    var spinner = el('span', 'ai-tool-chip-spinner');
    var label = el('span', 'ai-work-group-label');
    label.textContent = T.working;
    var caret = el('span', 'ai-tool-chip-caret');
    caret.textContent = '›';
    summary.append(spinner, label, caret);

    var body = el('div', 'ai-work-group-body');
    var inner = el('div', 'ai-work-group-body-inner');
    body.appendChild(inner);
    group.append(summary, body);

    var typing = buildTyping();
    var md = el('div', 'md');

    bubbleEl.append(group, typing.el, md);
    wrap.appendChild(bubbleEl);
    logEl.appendChild(wrap);
    scrollToBottom();

    var handle = {
      wrap: wrap,
      bubble: bubbleEl,
      group: group,
      summary: summary,
      label: label,
      spinner: spinner,
      caret: caret,
      body: body,
      inner: inner,
      thinking: typing,
      md: md,
      rows: {},
      count: 0,
      autoOpen: true,   // 跑的时候默认展开，跑完自动收起
      userOpen: null    // 用户点过就以用户为准（点击永远赢过自动）
    };

    group.classList.remove('hidden');
    applyOpen(handle);

    summary.addEventListener('click', function () {
      handle.userOpen = !isOpen(handle);
      applyOpen(handle);
    });

    return handle;
  }

  function isOpen(handle) {
    return handle.userOpen === null ? handle.autoOpen : handle.userOpen;
  }

  function applyOpen(handle) {
    var open = isOpen(handle);
    handle.body.classList.toggle('open', open);
    handle.caret.classList.toggle('open', open);
    handle.summary.setAttribute('aria-expanded', open ? 'true' : 'false');
  }

  /** 步骤推进：同一条（同 index）后到的事件把 running 换成 done/error，并补上结果。 */
  function updateStep(handle, step) {
    var index = typeof step.index === 'number' ? step.index : handle.count;
    var entry = handle.rows[index];

    if (!entry) {
      entry = buildStepRow(step);
      handle.rows[index] = entry;
      handle.inner.appendChild(entry.row);
      handle.count++;
    }

    var status = step.status || 'done';
    entry.icon.className = 'ai-step-icon ' + status;
    entry.icon.innerHTML = STEP_ICONS[status] || STEP_ICONS.done;

    if (step.args) {
      var args = entry.title.querySelector('.ai-step-args');
      if (!args) {
        args = el('span', 'ai-step-args');
        entry.title.appendChild(args);
      }
      args.textContent = step.args;
    }

    if (step.output) {
      entry.pre.textContent = step.output;
      entry.hasOutput = true;
      entry.title.classList.add('clickable');
    }

    /* 标签：还有 running 就「处理中…」并呼吸；全跑完就「已完成 · N 个步骤」并自动收起。 */
    var running = 0;
    Object.keys(handle.rows).forEach(function (key) {
      if (handle.rows[key].icon.className.indexOf('running') >= 0) running++;
    });

    if (running > 0) {
      handle.label.textContent = T.working;
      handle.summary.classList.add('running');
      handle.spinner.classList.remove('hidden');
      handle.autoOpen = true;
    } else {
      handle.label.textContent = T.worked(handle.count);
      handle.summary.classList.remove('running');
      handle.spinner.classList.add('hidden');
      handle.autoOpen = false;
    }

    /* 工具在跑的时候不需要"思考中"——屏幕上已经有沙漏在转了。
     * 工具全跑完、模型正在组织答复的那几秒再把它亮出来，人才知道"还在动"。 */
    setThinking(handle, running === 0);

    applyOpen(handle);
    if (atBottom()) scrollToBottom();
  }

  function setThinking(handle, on) {
    handle.thinking.el.classList.toggle('hidden', !on);
  }

  /** 收尾：停掉指示器、用回包里的 trace 校正步骤、写正文、挂用量。 */
  function settleAssistant(message) {
    var handle = pending;
    pending = null;
    if (!handle) return null;

    handle.thinking.stop();

    var trace = message.trace || [];
    if (trace.length) {
      /* 事件丢一条（面板刚打开 / PostWebMessage 偶发失败）时这里补齐。
       * trace 是宿主的全量事实，界面上的步骤只是它的投影。 */
      if (Object.keys(handle.rows).length !== trace.length) {
        handle.inner.replaceChildren();
        handle.rows = {};
        handle.count = 0;
      }
      trace.forEach(function (step) { updateStep(handle, step); });
    }

    var text = message.text || '（模型没有返回内容）';
    renderText(handle.md, text);

    var chip = usageChip(message.prompt_tokens, message.completion_tokens, false);
    if (chip) {
      var box = el('div', 'ai-message-usage');
      box.appendChild(chip);
      handle.bubble.appendChild(box);
    }

    addSessionUsage(message.prompt_tokens, message.completion_tokens);

    /* 「已应用 N 项修改 [撤销]」只在这一轮真落了盘时出现；
     * 纯问答、预演、失败轮都不挂——挂了就是在暗示"我改了东西"。 */
    if ((message.applied_ops || 0) > 0) {
      handle.bubble.appendChild(buildApplied(message));
    }

    /* 消息工具栏（ADR-054）：复制 / 重新生成 / 回滚。
     * 刚 settle 的这条就是最后一条，所以「重新生成」无条件考虑；历史气泡另走 renderHistory。 */
    var toolbar = buildToolbar(text, {
      regen: lastUserText ? regenerate : null,
      rollback: message.rollback || null
    });
    if (toolbar) handle.wrap.appendChild(toolbar);

    if (!handle.count) handle.group.classList.add('hidden');

    if (atBottom()) scrollToBottom();
    refreshChrome();
    return handle;
  }

  /**
   * 重新生成（ADR-054）：同一句再答一次，不是再问一遍。
   *
   * 两条语义：
   *  · **复用发出那一刻的选区与附件**（`lastSentScope` / `lastSentAttachments`）——
   *    用户此刻多半已经换了选区，重读会把答案引到另一段文字上；
   *  · **原地替换**上一条回答。追加会在界面上留下两版回答，用户分不清哪版算数；
   *    宿主那边也做了同一件事（`PaneSupport.DropLastTurn` 先把上一对问答删掉）。
   */
  function regenerate() {
    if (busy || !lastUserText) return;

    var stale = logEl.querySelectorAll('.msg.assistant');
    if (stale.length) {
      var last = stale[stale.length - 1];
      if (last.parentNode) last.remove();
    }

    busy = true;
    scopeFrozen = lastSentScope;
    scopePreviewOpen = false;
    sendEl.disabled = true;
    pending = beginAssistant();
    refreshChrome();

    post({
      type: 'chat',
      text: lastUserText,
      regen: true,
      scope: lastSentScope || null,
      meta: chatMeta(lastSentScope, lastSentAttachments)
    });
  }

  function finish() {
    busy = false;
    scopeFrozen = null;
    scopePreviewOpen = false;
    sendEl.disabled = false;
    refreshChrome();
    // 模型可能刚改过文档/选区，收尾立刻同步一次，不必等下一轮轮询
    post({ type: 'selection_get' });
    if (hostName === 'word') {
      post({ type: 'queue_list' });
      // 这一轮可能落了修订（开关开着时所有写入都是修订），条数要跟着变
      post({ type: 'revisions_get' });
    }
  }

  function autoGrow() {
    inputEl.style.height = 'auto';
    inputEl.style.height = Math.min(inputEl.scrollHeight, 132) + 'px';
  }

  /* 「新对话」只在有内容时出现：空对话上挂一颗按钮只是噪音。 */
  function hasConversation() {
    return !!(logEl.querySelector('.msg') || logEl.querySelector('.history-sep'));
  }

  function refreshChrome() {
    newChatEl.classList.toggle('hidden', !hasConversation() || busy);
    renderComposerHeader();
    renderRevSwitch();
    renderRevisionBar();
  }

  /* ── composer 头部：选区 chip + 附件 chip ──
   * 页面只认宿主给的结构化事实，不认 Excel/Word 的 COM 形状；中文全从 T 表出。
   * 两条纪律：
   *  · 跑模型时 chip 说的是**发出那一刻**冻结的范围，×(is-locked) 要收掉；
   *  · × 在 Word 侧把选区折叠成光标，Excel 侧只记"这一块先别提示"，
   *    换了选区就重新出现——从不假装改了用户的选区。 */
  function scopeKey(s) {
    if (!s) return '';
    return (s.sheet || '') + '!' + (s.a1 || '') + '|' + (s.chars || 0)
      + '|' + (s.text || '').slice(0, 40);
  }

  function activeScope() {
    var s = busy ? scopeFrozen : scope;
    if (!s || !s.has) return null;
    if (!busy && scopeDismissedKey && scopeDismissedKey === scopeKey(s)) return null;
    return s;
  }

  function scopeLabel(s) {
    if (s.host === 'word') return T.scopeWords(s.chars || 0);
    var names = s.column_names || [];
    if (names.length === 1) return T.scopeColumn(names[0]);
    if (names.length > 1) return T.scopeColumns(names);
    return T.scopeRange(s.a1 || '');
  }

  function extOf(name) {
    var dot = String(name || '').lastIndexOf('.');
    return dot >= 0 ? String(name).slice(dot + 1).slice(0, 5) : 'txt';
  }

  function dismissScope(s) {
    if (s.host === 'word') post({ type: 'selection_clear' });
    // 两边都记 key：Word 等宿主回 has=false 的那一瞬也不该把 chip 闪回来
    scopeDismissedKey = scopeKey(s);
    scopePreviewOpen = false;
    renderComposerHeader();
  }

  /* ── 编辑队列（ADR-052，Word 专用） ───────────────────────────────
   * 只有 Word 攒批：Excel 是「不确认 + 撤销」，没有等价的多处待办。
   * 卡片在 composer 头部最上面；「加入队列」从选区 chip 就地展开一行输入框。
   * 发送只发一条 queue_send，提示词由宿主合成——页面绝不自己拼模型指令。 */
  function queueCardVisible() {
    return hostName === 'word' && (queue.count > 0 || queueComposing || queueSending);
  }

  function sendableQueueItems() {
    return (queue.items || []).filter(function (it) { return it.sendable; });
  }

  /** 头部里有输入框正在编辑时不重绘，否则 1.2s 的轮询会把指令和光标一起吃掉。 */
  function editingInHeader() {
    var a = document.activeElement;
    return !!(a && composerHeaderEl && composerHeaderEl.contains(a) &&
      (a.tagName === 'INPUT' || a.tagName === 'TEXTAREA'));
  }

  function queueDisplay(n) { return T.queueBatch(n); }

  function sendQueue() {
    if (busy || queueSending || !sendableQueueItems().length) return;
    queueSending = true;
    post({ type: 'queue_send', display: queueDisplay(sendableQueueItems().length) });
    renderComposerHeader();
  }

  /** 用户气泡上的只读回显：发出那一刻的条目快照（队列本身马上就清空了）。 */
  function decorateQueueBubble(wrap, items) {
    if (!wrap || !items.length) return;
    var box = el('div', 'ai-msg-queue');
    var list = el('ol', 'ai-msg-queue-list');
    items.forEach(function (it) {
      var li = el('li');
      var p = el('span', 'ai-msg-queue-para');
      p.textContent = T.queueParagraph(it.paragraph);
      li.appendChild(p);
      var text = el('span');
      text.textContent = ' · ' + (it.instruction || '');
      li.appendChild(text);
      list.appendChild(li);
    });
    box.appendChild(list);
    wrap.insertBefore(box, wrap.firstChild);
  }

  function renderQueueCard() {
    var card = el('div', 'ai-queue' + (queueExpanded ? '' : ' is-collapsed'));

    var head = el('div', 'ai-queue-head');
    var title = el('span', 'ai-queue-title');
    title.textContent = T.queueTitle(queue.count, queue.max);
    head.appendChild(title);

    if (queue.count >= 4) {
      var toggle = el('button', 'ai-queue-toggle');
      toggle.type = 'button';
      toggle.textContent = queueExpanded ? T.queueCollapse : T.queueExpand;
      toggle.addEventListener('click', function () {
        queueExpanded = !queueExpanded;
        renderComposerHeader();
      });
      head.appendChild(toggle);
    }

    head.appendChild(el('span', 'ai-queue-spacer'));

    var clear = el('button', 'ai-queue-clear');
    clear.type = 'button';
    clear.textContent = T.queueClear;
    clear.disabled = busy || queueSending || queue.count === 0;
    clear.addEventListener('click', function () { post({ type: 'queue_clear' }); });
    head.appendChild(clear);

    var send = el('button', 'ai-queue-send');
    send.type = 'button';
    send.textContent = queueSending ? T.queueSending : T.queueSend(queue.sendable);
    send.disabled = busy || queueSending || queue.sendable === 0;
    send.addEventListener('click', sendQueue);
    head.appendChild(send);
    card.appendChild(head);

    if (!queueExpanded) {
      var hint = el('div', 'ai-queue-collapsed');
      hint.textContent = queue.sendable + ' 条可发送 · ' + (queue.count - queue.sendable) + ' 条已失效';
      card.appendChild(hint);
      return card;
    }

    var list = el('div', 'ai-queue-list');
    (queue.items || []).forEach(function (it, i) {
      var row = el('div', 'ai-queue-item' + (it.alive ? '' : ' is-dead'));

      var jump = el('button', 'ai-queue-jump');
      jump.type = 'button';
      jump.textContent = String(i + 1);
      jump.title = T.queueJump;
      jump.disabled = !it.alive;
      jump.addEventListener('click', function () { post({ type: 'queue_goto', qid: it.qid }); });
      row.appendChild(jump);

      var body = el('div', 'ai-queue-body');
      var quote = el('div', 'ai-queue-quote');
      if (it.alive) quote.textContent = '「' + (it.text || it.captured_text || '') + '」';
      else { quote.textContent = T.queueDead; quote.title = T.queueDeadTip; }
      body.appendChild(quote);

      var para = el('span', 'ai-queue-para');
      para.textContent = T.queueParagraph(it.paragraph);
      body.appendChild(para);

      /* 失效项不能改要求：原文已经不在了，改了也发不出去。 */
      if (it.alive) {
        var inst = el('input', 'ai-queue-instruction');
        inst.type = 'text';
        inst.value = it.instruction || '';
        inst.placeholder = T.queueInstructionTip;
        inst.title = T.queueInstructionTip;
        inst.addEventListener('change', function () {
          it.instruction = inst.value;
          post({ type: 'queue_update', qid: it.qid, instruction: inst.value });
        });
        body.appendChild(inst);
      }
      row.appendChild(body);

      var x = el('button', 'ai-queue-remove');
      x.type = 'button';
      x.textContent = '×';
      x.title = T.queueRemove;
      x.setAttribute('aria-label', T.queueRemove);
      x.addEventListener('click', function () { post({ type: 'queue_remove', qid: it.qid }); });
      row.appendChild(x);
      list.appendChild(row);
    });

    card.appendChild(list);
    return card;
  }

  function renderQueueAdd() {
    var row = el('div', 'ai-queue-add');

    var inp = el('input', 'ai-queue-add-input');
    inp.type = 'text';
    inp.value = queueDraft;
    inp.placeholder = T.queueAddPlaceholder;
    inp.title = T.queueAddTip;
    inp.addEventListener('input', function () { queueDraft = inp.value; });
    inp.addEventListener('keydown', function (e) {
      if (e.key === 'Enter') { e.preventDefault(); submit(); }
    });

    var ok = el('button', 'ai-queue-add-ok');
    ok.type = 'button';
    ok.textContent = T.queueAddOk;

    var cancel = el('button', 'ai-queue-add-cancel');
    cancel.type = 'button';
    cancel.textContent = T.queueAddCancel;

    function submit() {
      var text = (inp.value || '').trim();
      if (!text) { inp.focus(); return; }
      queueComposing = false;
      queueDraft = '';
      post({ type: 'queue_add', instruction: text });
      renderComposerHeader();
    }

    ok.addEventListener('click', submit);
    cancel.addEventListener('click', function () {
      queueComposing = false;
      queueDraft = '';
      renderComposerHeader();
    });

    row.append(inp, ok, cancel);
    return row;
  }

  /* ── 修订开关 + 汇总条（ADR-053，Word 专用） ──────────────────────
   * 开关就是文档级 TrackRevisions：点一下发意图，**等宿主读回来**再改外观；
   * 设不上（文档被保护）时不假装打开了，直接说一句。
   * 汇总条只列宿主给的条目，逐条接受/拒绝**一条一次调用**——每决定一条，
   * 后面条目的索引会前移，批量按快照索引执行会接受/拒绝到别的修订上。 */
  function kindLabel(kind) {
    if (kind === 'insert') return T.revKindInsert;
    if (kind === 'delete') return T.revKindDelete;
    if (kind === 'format') return T.revKindFormat;
    return T.revKindOther;
  }

  function renderRevSwitch() {
    if (!revTrackEl) return;

    var on = !!revisions.track;
    revTrackEl.classList.toggle('hidden', hostName !== 'word');
    revTrackEl.classList.toggle('is-on', on);
    revTrackEl.disabled = revTrackBusy;
    revTrackLabelEl.textContent = on ? T.revSwitchOn : T.revSwitchOff;
    revTrackEl.title = on ? T.revSwitchTipOn : T.revSwitchTipOff;
  }

  function decideRevision(mode, item) {
    if (revBusy) return;

    revBusy = true;
    renderRevisionBar();

    /* 单条要把 Get 时看到的 type / text 一起送回去：宿主先重验"还是原来那条"再动手。 */
    post(item
      ? {
        type: 'revisions_decide',
        mode: mode,
        index: item.index,
        expect_type: item.type,
        expect_text: item.text
      }
      : { type: 'revisions_decide', mode: mode, all: true });
  }

  /** 多选 / 按作者批量决定：把选中的 index 或作者交给宿主，由它逐条重验 + 倒序执行。 */
  function decideMany(mode, indexes, author) {
    if (revBusy) return;
    revBusy = true;
    renderRevisionBar();

    var payload = { type: 'revisions_decide_many', mode: mode };
    if (indexes && indexes.length) payload.indexes = indexes;
    if (author) payload.author = author;
    post(payload);
  }

  function renderRevisionBar() {
    if (!revisionBarEl) return;

    var show = hostName === 'word' && revisions.total > 0;
    revisionBarEl.classList.toggle('hidden', !show);
    revisionBarEl.replaceChildren();
    if (!show) return;

    // 列表一刷新，索引就会前移：只保留还在当前列表里的勾选，别按旧索引动手
    var valid = revisions.items.map(function (it) { return it.index; });
    revSelected = revSelected.filter(function (i) { return valid.indexOf(i) >= 0; });

    var head = el('div', 'ai-rev-head');

    var title = el('span', 'ai-rev-title');
    title.textContent = T.revTitle(revisions.total);
    head.appendChild(title);
    head.appendChild(el('span', 'ai-rev-spacer'));

    [['accept', T.revAcceptAll, ''], ['reject', T.revRejectAll, ' is-reject']].forEach(function (spec) {
      var b = el('button', 'ai-rev-all' + spec[2]);
      b.type = 'button';
      b.textContent = spec[1];
      b.title = T.revAllTip;
      b.disabled = revBusy || revisions.total === 0;
      b.addEventListener('click', function () { decideRevision(spec[0], null); });
      head.appendChild(b);
    });

    var toggle = el('button', 'ai-rev-toggle');
    toggle.type = 'button';
    toggle.textContent = revExpanded ? T.revCollapse : T.revExpand;
    toggle.addEventListener('click', function () {
      revExpanded = !revExpanded;
      renderRevisionBar();
    });
    head.appendChild(toggle);

    revisionBarEl.appendChild(head);
    if (!revExpanded) return;

    var list = el('div', 'ai-rev-list');
    revisions.items.forEach(function (item) {
      var row = el('div', 'ai-rev-row is-' + (item.kind || 'other'));

      var check = el('input', 'ai-rev-check');
      check.type = 'checkbox';
      check.title = T.revSelectTip;
      check.checked = revSelected.indexOf(item.index) >= 0;
      check.addEventListener('change', function () {
        var at = revSelected.indexOf(item.index);
        if (check.checked && at < 0) revSelected.push(item.index);
        if (!check.checked && at >= 0) revSelected.splice(at, 1);
        renderRevisionBar();
      });
      row.appendChild(check);

      var tag = el('span', 'ai-rev-tag');
      tag.textContent = kindLabel(item.kind);
      row.appendChild(tag);

      var text = el('span', 'ai-rev-text');
      text.textContent = item.text || '（空）';
      text.title = item.text || '';
      row.appendChild(text);

      var para = el('span', 'ai-rev-para');
      para.textContent = T.revParagraph(item.paragraph);
      row.appendChild(para);

      ['accept', 'reject'].forEach(function (mode) {
        var b = el('button', 'ai-rev-act' + (mode === 'reject' ? ' is-reject' : ''));
        b.type = 'button';
        b.textContent = revBusy ? T.revDeciding : (mode === 'accept' ? T.revAccept : T.revReject);
        b.disabled = revBusy;
        b.addEventListener('click', function () { decideRevision(mode, item); });
        row.appendChild(b);
      });

      list.appendChild(row);
    });

    revisionBarEl.appendChild(list);

    /* 批量决定（accept_changes：ids 多选 / author 组合）。
       宿主会逐条重验身份并倒序执行，页面不自己算索引。 */
    var bulk = el('div', 'ai-rev-bulk');
    var authors = [];
    revisions.items.forEach(function (it) {
      if (it.author && authors.indexOf(it.author) < 0) authors.push(it.author);
    });

    var sel = el('select', 'ai-rev-author');
    var any = el('option');
    any.value = '';
    any.textContent = T.revAuthorAny;
    sel.appendChild(any);
    authors.forEach(function (a) {
      var o = el('option');
      o.value = a;
      o.textContent = a;
      o.selected = (a === revAuthor);
      sel.appendChild(o);
    });
    sel.addEventListener('change', function () {
      revAuthor = sel.value;
      renderRevisionBar();
    });
    bulk.appendChild(sel);

    [['accept', T.revAccept], ['reject', T.revReject]].forEach(function (spec) {
      var picked = el('button', 'ai-rev-bulk-btn' + (spec[0] === 'reject' ? ' is-reject' : ''));
      picked.type = 'button';
      picked.textContent = spec[1] + T.revSelected;
      picked.title = T.revSelectTip;
      picked.disabled = revBusy || revSelected.length === 0;
      picked.addEventListener('click', function () {
        decideMany(spec[0], revSelected.slice(), null);
      });
      bulk.appendChild(picked);

      var byAuthor = el('button', 'ai-rev-bulk-btn' + (spec[0] === 'reject' ? ' is-reject' : ''));
      byAuthor.type = 'button';
      byAuthor.textContent = spec[1] + T.revByAuthor;
      byAuthor.disabled = revBusy || !revAuthor;
      byAuthor.addEventListener('click', function () {
        decideMany(spec[0], null, revAuthor);
      });
      bulk.appendChild(byAuthor);
    });
    revisionBarEl.appendChild(bulk);

    if (revisions.truncated) {
      var note = el('div', 'ai-rev-note');
      note.textContent = T.revTruncated(revisions.items.length, revisions.total);
      revisionBarEl.appendChild(note);
    }
  }

  /** .ai-partial-card：截断且本轮已有改动落盘时，让用户决定去留。
   *  「放弃」直接复用 undo 通道（不经模型），「采用」只是把卡片收掉。 */
  function renderPartialCard() {
    var card = el('div', 'ai-queue ai-partial-card');
    card.id = 'partial-card';

    var head = el('div', 'ai-queue-head');
    var title = el('span', 'ai-queue-title');
    title.textContent = T.partialTitle;
    head.appendChild(title);
    card.appendChild(head);

    var hint = el('div', 'ai-queue-hint');
    hint.textContent = T.partialBody(activePartial.blocks);
    card.appendChild(hint);

    var actions = el('div', 'ai-partial-actions');
    var discard = el('button', 'ai-partial-btn');
    discard.type = 'button';
    discard.textContent = T.partialDiscard;
    discard.addEventListener('click', function () {
      post({ type: 'undo', ids: activePartial.ids.slice() });
      activePartial = null;
      renderComposerHeader();
    });

    var adopt = el('button', 'ai-partial-btn is-primary');
    adopt.type = 'button';
    adopt.textContent = T.partialAdopt;
    adopt.addEventListener('click', function () {
      meta(T.partialAdopted);
      activePartial = null;
      renderComposerHeader();
    });

    actions.append(discard, adopt);
    card.appendChild(actions);
    return card;
  }

  function renderComposerHeader() {
    if (!composerHeaderEl) return;

    var s = activeScope();
    var show = !!s || attachments.length > 0 || queueCardVisible() || !!activePartial;
    composerHeaderEl.classList.toggle('hidden', !show);
    composerHeaderEl.replaceChildren();

    if (activePartial) composerHeaderEl.appendChild(renderPartialCard());
    if (queueCardVisible()) composerHeaderEl.appendChild(renderQueueCard());

    if (s) {
      var row = el('div', 'ai-scope-row');
      var hint = el('div', 'ai-scope-hint' + (busy ? ' is-locked' : ''));
      hint.title = busy ? T.scopeLockedTip
        : (s.clamped ? T.scopeClampedTip + ' · ' + T.scopeTip : T.scopeTip);

      var label;
      if (s.host === 'word') {
        label = el('button', 'ai-scope-label');
        label.type = 'button';
        label.title = T.scopePreviewTip;
        label.setAttribute('aria-expanded', scopePreviewOpen ? 'true' : 'false');
        label.addEventListener('click', function () {
          scopePreviewOpen = !scopePreviewOpen;
          renderComposerHeader();
        });
      } else {
        label = el('span', 'ai-scope-label');
      }
      label.textContent = scopeLabel(s);
      hint.appendChild(label);

      if (!busy) {
        var clear = el('button', 'ai-scope-clear');
        clear.type = 'button';
        clear.textContent = '×';
        clear.title = T.scopeClear;
        clear.setAttribute('aria-label', T.scopeClear);
        clear.addEventListener('click', function () { dismissScope(s); });
        hint.appendChild(clear);

        /* 入口挂在选区 chip 上，没有浮层（ADR-052）。
         * 点开就地写一句要求，确认时宿主把当前选区做成 Bookmark 锚点。 */
        if (s.host === 'word' && !queueComposing) {
          var add = el('button', 'ai-scope-add');
          add.type = 'button';
          add.textContent = T.queueAdd;
          add.title = T.queueAddTip;
          add.addEventListener('click', function () {
            queueComposing = true;
            queueDraft = '';
            renderComposerHeader();
            var inp = composerHeaderEl.querySelector('.ai-queue-add-input');
            if (inp) inp.focus();
          });
          hint.appendChild(add);
        }
      }
      row.appendChild(hint);

      /* 选区预设：有选区时给几条预设指令，点一下就按当前选区发出去。
         我们没有真正的浮层，挂在选区 chip 下方（与 ADR-052 的队列入口同一处偏差）。 */
      if (!busy && !queueComposing) {
        var presets = el('div', 'ai-scope-presets');
        var presetList = (hostName === 'word')
          ? [T.presetPolish, T.presetShorten, T.presetExpand]
          : [T.presetAnalyze, T.presetValidate];
        presetList.forEach(function (text) {
          var b = el('button', 'ai-scope-preset');
          b.type = 'button';
          b.textContent = text;
          b.title = T.presetTip;
          b.addEventListener('click', function () {
            inputEl.value = text;
            send();
          });
          presets.appendChild(b);
        });
        row.appendChild(presets);
      }

      if (scopePreviewOpen && s.host === 'word') {
        var preview = el('div', 'ai-scope-preview');
        var text = s.text || '';
        preview.textContent = text + ((s.chars || 0) > text.length ? '…' : '');
        row.appendChild(preview);
      }
      composerHeaderEl.appendChild(row);

      if (queueComposing && hostName === 'word') composerHeaderEl.appendChild(renderQueueAdd());
    }

    /* 没有选区 chip 时也能展开输入框（例如刚点过 × 又想加一条已有队列）。 */
    if (queueComposing && hostName === 'word' && !s) {
      composerHeaderEl.appendChild(renderQueueAdd());
    }

    if (attachments.length) {
      var box = el('div', 'ai-attachments');
      attachments.forEach(function (a) {
        var chip = el('span', 'ai-attachment');
        chip.title = a.name + ' · ' + T.attachmentSize(a.chars || 0) + ' · ' + T.attachmentTip;

        var badge = el('span', 'ai-attachment-ext');
        badge.textContent = extOf(a.name);
        var name = el('span', 'ai-attachment-name');
        name.textContent = a.name;
        var size = el('span', 'ai-attachment-size');
        size.textContent = T.attachmentSize(a.chars || 0);
        var x = el('button', 'ai-attachment-remove');
        x.type = 'button';
        x.textContent = '×';
        x.title = T.attachmentRemove;
        x.setAttribute('aria-label', T.attachmentRemove);
        x.addEventListener('click', function () {
          post({ type: 'attach_remove', id: a.id });
        });

        chip.append(badge, name, size, x);
        box.appendChild(chip);
      });
      composerHeaderEl.appendChild(box);
    }
  }

  /** 历史气泡的快照形状只在这一处定义（ADR-054）：宿主把它原样存进 jsonl，
   *  history 回包再原样给回来。中文全在页面，宿主只搬数据。 */
  function chatMeta(scope, atts, queue) {
    var m = {};
    if (scope) m.scope = scope;
    if (atts && atts.length) m.attachments = atts;
    if (queue && queue.length) m.queue = queue;
    return Object.keys(m).length ? m : null;
  }

  /** 用户气泡上的只读回显：发出那一刻的选区与附件快照（照 AiScopeQuote / SentAttachments）。 */
  function decorateUserBubble(wrap, s, atts) {
    if (atts && atts.length) {
      var list = el('div', 'ai-msg-attachments');
      atts.forEach(function (a) {
        var item = el('span', 'ai-msg-attachment');
        var badge = el('span', 'ai-attachment-ext');
        badge.textContent = extOf(a.name);
        var name = el('span', 'ai-attachment-name');
        name.textContent = a.name;
        item.append(badge, name);
        list.appendChild(item);
      });
      wrap.insertBefore(list, wrap.firstChild);
    }

    if (s) {
      var quote = el('div', 'ai-msg-scope');
      var label = el('span', 'ai-msg-scope-label');
      label.textContent = scopeLabel(s);
      quote.appendChild(label);
      if (s.text) {
        var text = el('div', 'ai-msg-scope-text');
        text.textContent = s.text;
        quote.appendChild(text);
      }
      wrap.insertBefore(quote, wrap.firstChild);
    }
  }

  /** 面板停靠（ADR-060）：`paneSide` 是唯一状态，两枚按钮的图标都由它推出。
   *
   *  底稿 SVG（app.html）画的是：
   *   · 移到另一侧 —— 竖线在右、箭头向右，即"面板会去右边"；
   *   · 收起       —— 竖线在左、箭头向左，即"面板在左边、往左收"。
   *
   *  所以两枚**同条件**镜像（都在面板停右侧时翻转），翻转后：
   *   · 面板在右 → 移到另一侧「箭头向左」（目标左）+ 收起「箭头向右」（往右收）
   *   · 面板在左 → 移到另一侧「箭头向右」（目标右）+ 收起「箭头向左」（往左收）
   *
   *  两个箭头永远相反，不会出现"两枚都指同一侧、一个说移到左一个说收起"；
   *  「面板在左时那颗向左箭头的按钮是收起」正是这条规则的结果，不是特例。
   *
   *  宿主不支持换侧时（Word 实测如此）把按钮藏掉：能力不存在就不要摆在界面上，
   *  提示只说一次，不随每次读状态重复刷屏。 */
  function applyPaneSide(side) {
    if (side === 'unsupported' || side === 'failed') {
      paneSideMovable = false;
      if (!paneSideWarned) {
        paneSideWarned = true;
        meta(T.moveUnsupported, 'warn');
      }
      syncSideButton();
      return;
    }

    if (side === 'left' || side === 'right') paneSide = side;
    syncSideButton();
  }

  /** 按钮的文案、禁用、显隐、箭头方向全部在这一处算（别再各写一份）。 */
  function syncSideButton() {
    var onLeft = paneSide === 'left';

    if (paneSideMovable) {
      moveSideEl.title = onLeft ? T.moveRight : T.moveLeft;
      moveSideEl.classList.remove('hidden');
      moveSideEl.disabled = false;
    } else {
      moveSideEl.title = T.moveUnsupported;
      moveSideEl.disabled = true;
      moveSideEl.classList.add('hidden');
    }
    moveSideEl.setAttribute('aria-label', moveSideEl.title);

    // 同条件镜像：两枚按钮的底稿方向相反，所以同翻同不翻，视觉上就永远反向
    moveSideEl.classList.toggle('flipped', !onLeft);
    collapseEl.classList.toggle('flipped', !onLeft);
  }

  /* ── 发送 ── */

  /** 这条用户消息没送到模型：标一行红字 + 一颗「重试」。点重试复用同一条气泡，不新开一条。 */
  function markUndelivered(wrap, text) {
    if (!wrap || wrap.querySelector('.ai-undelivered')) return;

    var row = el('div', 'ai-undelivered');
    var label = el('span');
    label.textContent = T.undelivered;

    var retry = el('button', 'ai-retry-btn');
    retry.type = 'button';
    retry.textContent = T.retry;
    retry.addEventListener('click', function () {
      if (busy) return;
      send(text);
    });

    row.append(label, retry);
    wrap.appendChild(row);
    if (atBottom()) scrollToBottom();
  }

  /**
   * 发一轮。`override` 有值 = 重发某句已有的提问（重试按钮），此时不动输入框、
   * 也不新加用户气泡；否则从输入框取。
   */
  function send(override) {
    var fromInput = typeof override !== 'string';
    var text = (fromInput ? inputEl.value : override).trim();
    if (!text || busy) return;

    activePartial = null;   // 新一轮开始，上一轮的采用/放弃卡片不该还挂着

    /* 发出这一刻的状态要定格：chip 之后还会跟着用户改选区变，
     * 但这条气泡上挂的必须是当时那一块（AiScopeQuote 同理）。 */
    /* 重试复用的是同一条气泡，快照也必须是当时那一份——不能拿当下的选区
       去覆盖气泡上已经挂好的只读引用块（ADR-054 的历史回显同理）。 */
    var sentScope = fromInput ? activeScope() : (lastSentScope || activeScope());
    var sentAttachments = fromInput ? attachments.slice()
      : (lastSentAttachments.length ? lastSentAttachments.slice() : attachments.slice());

    /* 「重新生成」整轮要用这一份（ADR-054）：它说的是"同一句、同一个范围再答一次"，
     * 不是"按现在选的东西再答一次"。 */
    lastSentScope = sentScope;
    lastSentAttachments = sentAttachments;

    var empty = logEl.querySelector('.empty');
    if (empty) empty.remove();

    if (fromInput) {
      lastUserEl = bubble('user', text);
      decorateUserBubble(lastUserEl, sentScope, sentAttachments);
      lastUserText = text;
      inputEl.value = '';
      autoGrow();
    } else if (lastUserEl) {
      // 同一句重发：留着「未发送成功」会看起来像又失败了一次
      var mark = lastUserEl.querySelector('.ai-undelivered');
      if (mark) mark.remove();
    }

    busy = true;
    scopeFrozen = sentScope;
    scopePreviewOpen = false;
    sendEl.disabled = true;
    pending = beginAssistant();
    refreshChrome();

    post({ type: 'chat', text: text, meta: chatMeta(sentScope, sentAttachments) });
  }

  function nextAutotest() {
    if (!autotestQueue.length) return;

    autotestIndex++;
    if (autotestIndex < autotestQueue.length) {
      setTimeout(function () {
        inputEl.value = autotestQueue[autotestIndex];
        send();
      }, 300);
      return;
    }

    post({ type: 'autotest_done', text: inputEl.value || '', tool_calls: autotestCalls });
  }

  /* ── 模型 chip 与弹层 ── */

  function renderChip() {
    modelNameEl.textContent = catalog.model || '未配置模型';
    chipEl.title = (catalog.supplier_name || '模型') + ' · ' + (catalog.model || '');
  }

  function renderModelList() {
    popVendorEl.textContent = catalog.supplier_name || '模型';
    popListEl.replaceChildren();

    var list = (catalog.suppliers || []).find(function (s) { return s.is_current; });
    var models = (list && list.models) || [];
    if (catalog.model && models.indexOf(catalog.model) < 0) models = [catalog.model].concat(models);

    models.forEach(function (name) {
      var item = document.createElement('button');
      item.className = 'pop-item';

      var label = document.createElement('span');
      label.textContent = name;

      item.appendChild(label);
      if (name === catalog.model) {
        var tick = document.createElement('span');
        tick.className = 'tick';
        tick.textContent = '✓';
        item.appendChild(tick);
      }

      // 点一下就是"换模型"——同一家供应商内部切换，不重填 key
      item.addEventListener('click', function () {
        closePop();
        inputEl.value = '';
        if (name === catalog.model) return;

        post({
          type: 'model_save',
          supplier: catalog.supplier,
          model: name,
          base_url: catalog.base_url,
          max_tokens: catalog.max_tokens,
          extra_body: catalog.extra_body || '',
          clear_extra_body: false
        });
      });

      popListEl.appendChild(item);
    });

    if (!models.length) {
      var empty = document.createElement('div');
      empty.className = 'combo-empty';
      empty.textContent = '这家还没给候选模型，去「管理模型」里手填';
      popListEl.appendChild(empty);
    }
  }

  function openPop() {
    renderModelList();
    popEl.classList.remove('hidden');
  }

  function closePop() {
    popEl.classList.add('hidden');
  }

  function togglePop() {
    if (popEl.classList.contains('hidden')) openPop();
    else closePop();
  }

  /* ── 模型设置 ── */

  function setStatus(text, cls) {
    cfgStatus.textContent = text || '';
    cfgStatus.className = 'wb-hint cfg-status' + (cls ? ' ' + cls : '');
  }

  function fillSupplierOptions() {
    cfgSupplier.replaceChildren();

    (catalog.suppliers || []).forEach(function (s) {
      var opt = document.createElement('option');
      opt.value = s.id;
      // 文案带"已存 Key"：哪家配过一眼看得出来，不用挨个点
      opt.textContent = s.name + (s.has_key ? ' · 已存 Key' : '');
      cfgSupplier.appendChild(opt);
    });

    cfgSupplier.value = cfgDraft.supplier;
  }

  /** 把某一家的地址、模型、Key 状态铺到表单上。**只改界面，不落盘。** */
  function applySupplier(id) {
    var hit = (catalog.suppliers || []).find(function (s) { return s.id === id; });
    if (!hit) return;

    cfgDraft.supplier = id;
    cfgDraft.models = hit.models || [];

    cfgBase.value = hit.base_url || '';
    cfgModel.value = hit.model || '';
    cfgKey.value = '';
    cfgKeyHint.textContent = hit.has_key ? '已存 Key（留空不改）' : '还没填';
    cfgKeyHint.className = 'wb-sub' + (hit.has_key ? ' ok' : ' warn');
    cfgSupNote.textContent = hit.note || '';
    cfgDoc.href = SUPPLIER_DOC[id] || SUPPLIER_DOC.deepseek;
    cfgModelHint.textContent = '';
    cfgModelHint.className = 'wb-sub';
    closeCombo();
    setStatus('');
  }

  function renderCombo() {
    cfgModelPanel.replaceChildren();

    var list = cfgDraft.models || [];
    if (!list.length) {
      var empty = document.createElement('div');
      empty.className = 'combo-empty';
      empty.textContent = '点「测试」拉取，或直接手填模型名';
      cfgModelPanel.appendChild(empty);
      return;
    }

    var cur = cfgModel.value.trim();
    list.forEach(function (name) {
      var item = document.createElement('div');
      item.className = 'combo-item' + (name === cur ? ' on' : '');

      var label = document.createElement('span');
      label.textContent = name;

      var tick = document.createElement('span');
      tick.className = 'ck';
      tick.textContent = '✓';

      item.append(label, tick);

      // mousedown 而不是 click：input 先失焦会触发 blur，面板一关 click 就落空了
      item.addEventListener('mousedown', function (e) {
        e.preventDefault();
        cfgModel.value = name;
        closeCombo();
        setStatus('');
      });

      cfgModelPanel.appendChild(item);
    });
  }

  function openCombo() {
    renderCombo();
    cfgModelPanel.classList.add('show');
  }

  function closeCombo() {
    cfgModelPanel.classList.remove('show');
  }

  function openModelSettings() {
    closePop();
    closeMenu();
    setStatus('');

    cfgDraft.supplier = catalog.supplier || 'custom';
    fillSupplierOptions();

    cfgModel.value = catalog.model || '';
    cfgBase.value = catalog.base_url || '';
    cfgMax.value = catalog.max_tokens || 8192;
    cfgExtra.value = catalog.extra_body || '';
    cfgFile.textContent = catalog.config_file || '';

    var hit = (catalog.suppliers || []).find(function (s) { return s.id === cfgDraft.supplier; });
    cfgSupNote.textContent = (hit && hit.note) || '';
    cfgDraft.models = (hit && hit.models) || [];

    cfgKey.value = '';
    cfgKeyHint.textContent = catalog.has_key ? '已存 Key（留空不改）' : '还没填';
    cfgKeyHint.className = 'wb-sub' + (catalog.has_key ? ' ok' : ' warn');
    cfgDoc.href = SUPPLIER_DOC[cfgDraft.supplier] || SUPPLIER_DOC.deepseek;

    modalEl.classList.remove('hidden');
    inputEl.blur();
  }

  function closeModelSettings() {
    modalEl.classList.add('hidden');
    closeCombo();
  }

  function currentPatch() {
    return {
      supplier: cfgSupplier.value,
      model: cfgModel.value.trim(),
      base_url: cfgBase.value.trim(),
      // 留空 = 不改；桥侧据此保留这家原有的 key
      api_key: cfgKey.value,
      max_tokens: Number(cfgMax.value) || null,
      extra_body: cfgExtra.value.trim(),
      clear_extra_body: cfgExtra.value.trim() === ''
    };
  }

  /** 本地先验一遍：坏 JSON 现在就说，别等请求打到后端才报。 */
  function checkExtraBody() {
    var raw = cfgExtra.value.trim();
    if (raw === '') return true;

    try {
      var v = JSON.parse(raw);
      if (v === null || typeof v !== 'object' || Array.isArray(v)) {
        setStatus('额外请求参数必须是 JSON 对象，例：{"thinking":{"type":"enabled"}}', 'err');
        return false;
      }
      return true;
    } catch (e) {
      setStatus('额外请求参数不是合法 JSON：' + e.message, 'err');
      return false;
    }
  }

  function testConnection() {
    if (!checkExtraBody()) return;

    btnTestConn.disabled = true;
    btnSaveCfg.disabled = true;
    setStatus('正在连…');

    post(Object.assign({ type: 'model_test' }, currentPatch()));
  }

  function saveModelSettings() {
    if (!checkExtraBody()) return;

    btnSaveCfg.disabled = true;
    setStatus('保存中…');

    post(Object.assign({ type: 'model_save' }, currentPatch()));
  }

  /* ── 菜单 ── */

  function toggleMenu() {
    closePop();
    if (menuEl.classList.contains('hidden')) menuEl.classList.remove('hidden');
    else menuEl.classList.add('hidden');
  }

  function closeMenu() {
    menuEl.classList.add('hidden');
  }

  /* ── 「＋」：添加文件 / 技能 ── */

  function closePlus() {
    plusMenuEl.classList.add('hidden');
    skillPanelEl.classList.add('hidden');
  }

  function togglePlus() {
    closePop();
    closeMenu();

    if (!plusMenuEl.classList.contains('hidden')) {
      closePlus();
      return;
    }

    plusMenuEl.classList.remove('hidden');

    // 技能列表只在第一次打开时拉一次；它是本地文件扫描，变了重开窗格就能刷到
    if (!skillsLoaded) post({ type: 'skills_get' });
  }

  /**
   * 读一个文件并交给后端登记。
   *
   * 进程内没有上传通道，所以走 FileReader 读文本 → WebMessage 传上去。
   * 代价是**只支持文本类文件**：xlsx/docx/pdf 读出来是一片替换字符，
   * 与其把乱码喂给模型，不如当场说清该怎么办。
   */
  function readOneFile(file) {
    if (file.size > 4 * 1024 * 1024) {
      meta('「' + file.name + '」超过 4MB，先截取需要的那一段再附加', 'err');
      return;
    }

    var reader = new FileReader();

    reader.onload = function () {
      var text = String(reader.result || '');
      var bad = (text.slice(0, 400).match(/\uFFFD/g) || []).length;

      if (bad > 8) {
        meta('「' + file.name + '」像是二进制文件，读不了。'
          + '另存为 CSV / TXT 再附加，或者直接让我读这张表。', 'err');
        return;
      }

      post({ type: 'attach', name: file.name, size: file.size, text: text });
    };

    reader.onerror = function () {
      meta('「' + file.name + '」读不出来', 'err');
    };

    reader.readAsText(file, 'utf-8');
  }

  function renderSkills(list) {
    skillPanelEl.replaceChildren();

    if (!list || !list.length) {
      var empty = document.createElement('div');
      empty.className = 'sub-empty';
      empty.textContent = '没有可用技能';
      skillPanelEl.appendChild(empty);
    }

    (list || []).forEach(function (skill) {
      var item = document.createElement('button');
      item.className = 'sub-item';

      var label = document.createElement('span');
      label.className = 'skill-name';
      label.textContent = skill.name;
      item.appendChild(label);

      /* description 来自 SKILL.md 的 front matter。有就显示——
       * 只给一个名字，用户分不清「月度对账」和「月度对账（简版）」到底差在哪。 */
      if (skill.description) {
        var hint = document.createElement('span');
        hint.className = 'skill-desc';
        hint.textContent = skill.description;
        item.appendChild(hint);
      }

      item.title = skill.prompt || '';

      item.addEventListener('click', function () {
        // 填进输入框而不是直接发：技能只是模板，用户还要补「哪张表、按哪列」
        inputEl.value = skill.prompt || skill.name;
        autoGrow();
        inputEl.focus();
        closePlus();
      });

      skillPanelEl.appendChild(item);
    });

    /* 导入入口放在列表末尾：这是低频动作，压在顶部会挤掉每天要用的技能。 */
    var importBtn = document.createElement('button');
    importBtn.className = 'sub-item sub-action';
    importBtn.textContent = '＋ 导入技能（.md / SKILL.md）';
    importBtn.addEventListener('click', function () {
      skillInputEl.value = '';        // 同一个文件连选两次也要能触发 change
      skillInputEl.click();
    });

    skillPanelEl.appendChild(importBtn);
  }

  /* ── 事件 ── */

  inputEl.addEventListener('input', autoGrow);

  inputEl.addEventListener('keydown', function (e) {
    if (e.key !== 'Enter' || e.shiftKey) return;

    // 中文输入法：compositionend 之后那次 keydown 的 isComposing 已经是 false，
    // 只有 keyCode 仍是 229。漏判就会"选词时按回车把半句话发出去"。
    if (e.isComposing || e.keyCode === 229) return;

    e.preventDefault();
    send();
  });

  sendEl.addEventListener('click', send);
  chipEl.addEventListener('click', togglePop);
  menuBtnEl.addEventListener('click', toggleMenu);
  plusBtnEl.addEventListener('click', togglePlus);

  /* 修订开关：只发意图，**外观等宿主读回来再改**。设不上（文档被保护）时会回
   * revisions_error，页面不会出现"我点了但没生效还装作开着"的样子。 */
  if (revTrackEl) {
    revTrackEl.addEventListener('click', function () {
      if (revTrackBusy) return;
      revTrackBusy = true;
      renderRevSwitch();
      post({ type: 'revisions_track', on: !revisions.track });
    });
  }

  /* ── 顶部三颗按钮 ── */

  /* 移到另一侧：只发意图，**位置由宿主读回来再回给我们**——
   * 有些宿主根本不支持左停靠，我们不在界面上装作移成功了。 */
  moveSideEl.addEventListener('click', function () {
    moveSideEl.disabled = true;
    post({ type: 'pane_side', side: paneSide === 'left' ? 'right' : 'left' });
  });

  /* 页面一加载就按默认 side 摆好图标：不能等宿主回话——
   * 否则底稿箭头（向右）和写死在 HTML 里的 title（"移到左侧"）当场自相矛盾，
   * 那正是"看着像箭头方向错了"的由来（ADR-060）。 */
  syncSideButton();

  /* 新对话：另起一条会话（旧的留在盘上，不删）。
   * 先本地清屏，再让宿主换会话——否则要等一个来回，用户会觉得按钮没反应。 */
  newChatEl.addEventListener('click', function () {
    if (busy) return;

    pending = null;
    logEl.replaceChildren();
    showEmpty();

    sessionTokens = { input: null, output: null };
    renderSessionUsage();

    // 置成空历史的签名：宿主回空 turns 时不再重建一遍（避免闪一下）
    lastTurnsSignature = '[]';
    attachments = [];
    post({ type: 'attach_clear' });   // 真删落盘，模型那边的附件清单同步清空

    // 新对话也要把队列连同文档里的书签一起撤掉：队列属于当前这一轮编辑，不是全局草稿
    queue = { items: [], count: 0, max: queue.max || 10, sendable: 0 };
    queueComposing = false;
    queueDraft = '';
    queueSending = false;
    queueExpanded = true;
    queueAutoCollapsed = false;
    if (hostName === 'word') post({ type: 'queue_clear' });
    refreshChrome();

    post({ type: 'chat_new' });
  });

  collapseEl.addEventListener('click', function () {
    post({ type: 'pane_hide' });
  });

  document.getElementById('btn-add-file').addEventListener('click', function () {
    // 点隐藏的 input —— WebView2 会弹系统文件对话框
    fileInputEl.click();
  });

  document.getElementById('btn-skills').addEventListener('click', function (e) {
    e.stopPropagation();
    if (skillPanelEl.classList.contains('hidden')) skillPanelEl.classList.remove('hidden');
    else skillPanelEl.classList.add('hidden');
  });

  fileInputEl.addEventListener('change', function () {
    var files = fileInputEl.files;
    if (files && files.length) Array.prototype.forEach.call(files, readOneFile);

    // 清空：同一个文件选第二次也要能触发 change
    fileInputEl.value = '';
    closePlus();
  });

  /* 导入技能：读文本交给后端落盘。
   * 不做格式校验的第二份实现——解析在 C# 的 SkillParser 里，前端只管把原文送过去，
   * 校验规则只有一处，两边才不会分叉。 */
  skillInputEl.addEventListener('change', function () {
    var files = skillInputEl.files;

    if (files && files.length) {
      Array.prototype.forEach.call(files, function (file) {
        var reader = new FileReader();

        reader.onload = function () {
          post({ type: 'skill_import', name: file.name, text: String(reader.result || '') });
        };

        reader.onerror = function () {
          meta('读不了 ' + file.name + '：' + (reader.error && reader.error.message), 'warn');
        };

        reader.readAsText(file, 'utf-8');
      });
    }

    skillInputEl.value = '';
  });

  document.getElementById('btn-open-model').addEventListener('click', openModelSettings);
  document.getElementById('btn-manage-models').addEventListener('click', openModelSettings);

  /* 启动行为开关（ADR-064）。**不先改界面**：发出去等宿主写盘并读回，回包到了才换字，
     否则写盘失败时页面显示"开"、下次启动还是不弹——界面骗人比没有开关更糟。 */
  function renderAutoOpen() {
    if (!autoOpenStateEl || !autoOpenBtnEl) return;

    autoOpenStateEl.textContent = autoOpenOn ? T.autoOpenOn : T.autoOpenOff;
    autoOpenBtnEl.title = autoOpenOn
      ? '开：打开 Office 时自动弹出面板'
      : '关：打开 Office 时不弹面板，点 Ribbon「打开面板」随时叫出来';
  }

  if (autoOpenBtnEl) {
    autoOpenBtnEl.addEventListener('click', function () {
      post({ type: 'pane_auto_open', on: !autoOpenOn });
    });

    renderAutoOpen();
  }

  document.getElementById('btn-clear-log').addEventListener('click', function () {
    closeMenu();

    // 清空 = 销毁这条会话的内容（和新对话不同：新对话是把旧的留着、另起一条）
    logEl.replaceChildren();
    showEmpty();

    sessionTokens = { input: null, output: null };
    renderSessionUsage();

    lastTurnsSignature = '[]';
    refreshChrome();

    post({ type: 'history_clear' });
  });

  document.getElementById('btn-close-modal').addEventListener('click', closeModelSettings);
  document.getElementById('btn-cancel-cfg').addEventListener('click', closeModelSettings);
  document.getElementById('modal-backdrop').addEventListener('click', closeModelSettings);
  btnTestConn.addEventListener('click', testConnection);
  btnSaveCfg.addEventListener('click', saveModelSettings);
  cfgSupplier.addEventListener('change', function () { applySupplier(cfgSupplier.value); });

  document.querySelector('.combo-btn').addEventListener('click', function () {
    if (cfgModelPanel.classList.contains('show')) closeCombo();
    else openCombo();
  });

  // 点空白处收起浮层。浮层都挂在 body 下，所以要判断"点到的是不是浮层内部"
  document.addEventListener('mousedown', function (e) {
    if (!popEl.classList.contains('hidden') && !popEl.contains(e.target) && e.target !== chipEl) closePop();
    if (!menuEl.classList.contains('hidden') && !menuEl.contains(e.target) && e.target !== menuBtnEl) closeMenu();
    if (!plusMenuEl.classList.contains('hidden') && !plusMenuEl.contains(e.target) && e.target !== plusBtnEl) closePlus();
    if (cfgModelPanel.classList.contains('show') && !cfgModelPanel.contains(e.target)) closeCombo();
  });

  document.addEventListener('keydown', function (e) {
    if (e.key !== 'Escape') return;

    // 先收最上面那层：模态框 > 浮层
    if (!modalEl.classList.contains('hidden')) closeModelSettings();
    else if (!popEl.classList.contains('hidden')) closePop();
    else if (!plusMenuEl.classList.contains('hidden')) closePlus();
    else if (!menuEl.classList.contains('hidden')) closeMenu();
  });

  /* ── 宿主消息 ── */

  window.chrome.webview.addEventListener('message', function (event) {
    var m = event.data || {};

    switch (m.type) {
      case 'history': {
        var turns = m.turns || [];
        var rollbacks = m.rollbacks || {};

        /* 同一份历史不重建：面板重开/重新拉取时内容一样就什么都不做，
           免得正在看的那一屏闪一下、滚动位置跳回底部。
           回退点也算进签名——回滚之后那几个按钮必须消失，不能还留着可点。 */
        var signature = JSON.stringify([
          turns.map(function (t) { return [t.role, t.content, t.meta || null]; }),
          Object.keys(rollbacks).sort()
        ]);
        if (signature === lastTurnsSignature) break;
        lastTurnsSignature = signature;

        logEl.replaceChildren();

        /* 历史与刚才说的必须能分开（ADR-048）：这条会话是按**当前工作簿**取的，
           时间取最近一条，用户一眼能看出"这是上次聊的"而不是"它自己刚动了手"。 */
        if (turns.length) {
          var newest = turns[turns.length - 1];
          var sep = document.createElement('div');
          sep.className = 'history-sep';
          sep.textContent = T.historySep + (newest.ts ? ' · ' + formatTime(newest.ts) : '');
          logEl.appendChild(sep);
        }

        var assistantAt = 0;
        turns.forEach(function (turn) {
          var isAssistant = turn.role === 'assistant';
          var wrap = bubble(isAssistant ? 'assistant' : 'user', turn.content || '', turn.ts, true);

          if (!isAssistant) {
            /* 历史气泡回显发出那一刻的选区 / 附件 / 队列（ADR-054）。
               全是只读快照：没有 ×，也不会被当成当前上下文发给模型。 */
            var snap = turn.meta || {};
            decorateUserBubble(wrap, snap.scope, snap.attachments);
            decorateQueueBubble(wrap, snap.queue || []);
            return;
          }

          /* 历史气泡只挂「复制」和「回滚」：
           * 重新生成要重跑模型并替换**最后一条**，而历史里的这条多半不是最后一条，
           * 点了会把半截会话的答案换掉——那不是"重新生成"，是改历史。 */
          var at = assistantAt++;
          var bar = buildToolbar(turn.content || '', {
            regen: null,
            rollback: rollbacks[String(at)] || null
          });
          if (bar) wrap.appendChild(bar);
        });

        if (!turns.length) showEmpty();
        refreshChrome();
        break;
      }

      /* 宿主边跑边推的一步。先来 running（沙漏转），同 index 再来 done/error（换勾/叉 + 结果）。 */
      case 'step':
        if (pending && m.step) updateStep(pending, m.step);
        break;

      case 'host_hello':
        connected = true;
        dotEl.className = 'dot on';
        menuInfoEl.textContent = (m.host || 'excel') + ' · ' + (m.tfm || '') + ' · 进程内';

        // 宿主不同，叫法不同：Excel 里是工作簿，Word 里是文档。
        // 页面是共用的，这种"一个词"的差别就在握手时改，别为它复制一份 HTML。
        hostName = m.host || 'excel';
        if (hostName === 'word') {
          inputEl.placeholder = '让 AI 分析或修改这份文档…';
          var emptyNode = logEl.querySelector('.empty');
          if (emptyNode) {
            var t = emptyNode.querySelector('.empty-title');
            var b = emptyNode.querySelector('.empty-body');
            if (t) t.textContent = T.emptyWordTitle;
            if (b) b.textContent = T.emptyWordBody;
          }
        }

        // 面板现在停在哪一侧：决定两枚按钮的箭头朝哪边（ADR-060）
        if (m.pane_side_movable === false) paneSideMovable = false;
        if (m.pane_side) applyPaneSide(m.pane_side);
        else syncSideButton();

        // 启动行为：宿主读的是 pane-layout.json 的真值，页面照它显示（ADR-064）
        if (typeof m.auto_open === 'boolean') {
          autoOpenOn = m.auto_open;
          renderAutoOpen();
        }

        // 重开面板时把 composer 头部恢复到宿主那边的真实状态（附件是落盘的）
        post({ type: 'attach_list' });
        post({ type: 'selection_get' });
        if (hostName === 'word') {
          post({ type: 'queue_list' });
          post({ type: 'revisions_get' });
        }
        refreshChrome();
        break;

      /* 宿主回读到的停靠位置。unsupported / failed 也如实过来——我们不假装移成功了。 */
      case 'pane_side':
        applyPaneSide(m.side);
        break;

      /* 启动行为的真值（ADR-064）：写盘之后宿主读回同一个文件再回包，
         页面只认这个回包，不在本地先改后对齐。 */
      case 'pane_auto_open':
        autoOpenOn = m.on === true;
        renderAutoOpen();
        break;

      case 'pane_hide':
        // 收起来了，页面这边什么都不用做：CTP 隐藏后它整个不可见
        break;

      case 'undo_done':
        settleUndo(m);
        break;

      case 'rollback_done':
        settleRollback(m);
        break;

      case 'model':
        catalog = m;
        renderChip();

        // 保存后回到这里的路径：重铺表单，让 has_key 从"还没填"变成"已存"
        if (!modalEl.classList.contains('hidden')) {
          cfgDraft.supplier = m.supplier || cfgDraft.supplier;
          fillSupplierOptions();
          cfgKey.value = '';
          cfgKeyHint.textContent = m.has_key ? '已存 Key（留空不改）' : '还没填';
          cfgKeyHint.className = 'wb-sub' + (m.has_key ? ' ok' : ' warn');
          cfgFile.textContent = m.config_file || '';

          setStatus(
            m.chat_ready
              ? '已保存并生效：' + (m.supplier_name || '') + ' · ' + m.model
              : '已保存，但还不能用：' + (m.problem || ''),
            m.chat_ready ? 'ok' : 'err');

          btnSaveCfg.disabled = false;
        }
        break;

      case 'model_test':
        btnTestConn.disabled = false;
        btnSaveCfg.disabled = false;

        // 拿到真实清单就覆盖候选——预设那几条只是"还没拉到时先能点的"
        if (Array.isArray(m.models) && m.models.length > 0) {
          cfgDraft.models = m.models;
          renderCombo();
          cfgModelHint.textContent = '已拉到 ' + m.models.length + ' 个';
          cfgModelHint.className = 'wb-sub ok';
        } else if (m.ok) {
          cfgModelHint.textContent = '没拉到清单，手填也行';
          cfgModelHint.className = 'wb-sub';
        }

        var keyInfo = m.key_length === undefined ? '' : 'key ' + m.key_length + ' 位…' + (m.key_tail || '');
        var head = m.ok ? (m.message || '连通') : (m.message || m.status || '失败');
        var tail = [keyInfo, (m.elapsed_ms || 0) + 'ms'].filter(Boolean).join(' · ');
        setStatus(head + (tail ? ' · ' + tail : ''), m.ok ? 'ok' : 'err');
        break;

      case 'model_error':
        btnSaveCfg.disabled = false;
        setStatus('保存失败：' + (m.message || ''), 'err');
        break;

      case 'skills':
        skillsLoaded = true;
        renderSkills(m.skills || []);
        break;

      case 'skill_imported':
        if (m.message) meta(m.message, m.ok ? '' : 'warn');
        if (m.ok && m.skills) {
          skillsLoaded = true;
          renderSkills(m.skills);
        }
        break;

      case 'skill_deleted':
        if (m.ok && m.skills) {
          skillsLoaded = true;
          renderSkills(m.skills);
        }
        break;

      case 'selection':
        scope = m;
        /* 用户点过 × 之后，只有**选区真的变了**才重新提示；同一块不许自己冒回来。 */
        if (scopeDismissedKey && scopeKey(m) !== scopeDismissedKey) scopeDismissedKey = null;
        if (!editingInHeader()) renderComposerHeader();
        break;

      /* 编辑队列（ADR-052）：宿主每次动作后推回全量状态，锚点是否失效只认宿主。
       * ≥4 条自动折叠一次；正在输入指令时不重绘，免得轮询把光标吃掉。 */
      case 'queue':
        queue = {
          items: (m.items || []).slice(),
          count: m.count || 0,
          max: m.max || 10,
          sendable: m.sendable || 0
        };
        if (queue.count >= 4 && !queueAutoCollapsed) {
          queueExpanded = false;
          queueAutoCollapsed = true;
        } else if (queue.count < 4 && queueAutoCollapsed) {
          queueExpanded = true;
          queueAutoCollapsed = false;
        }
        if (!editingInHeader()) renderComposerHeader();
        break;

      case 'queue_error':
        queueSending = false;
        meta(m.message || '队列操作失败', 'err');
        renderComposerHeader();
        break;

      /* 合并发送的权威回执：条数以宿主刚读回的锚点为准，页面那份可能已经过期。
       * 从这里才开始转圈，之前只是按钮灰着——失败时不会留下一个空的气泡。 */
      case 'queue_started': {
        queueSending = false;
        var sent = m.items || [];
        var body = queueDisplay(m.count || sent.length);
        var empty = logEl.querySelector('.empty');
        if (empty) empty.remove();

        lastUserEl = bubble('user', body);
        decorateQueueBubble(lastUserEl, sent);
        lastUserText = body;

        busy = true;
        scopeFrozen = null;
        scopePreviewOpen = false;
        sendEl.disabled = true;
        pending = beginAssistant();
        refreshChrome();
        break;
      }

      /* 修订（ADR-053）：开关与条目都以宿主读回为准。
       * ok=false + stale 表示「你点的那条已经变了」，回包**带着最新列表**，直接重绘即可，
       * 不让用户对着过期列表反复点。 */
      case 'revisions':
        revisions = {
          track: !!m.track,
          total: m.total || 0,
          items: (m.items || []).slice(),
          truncated: !!m.truncated,
          max: m.max || 50
        };
        revBusy = false;
        revTrackBusy = false;
        renderRevSwitch();
        renderRevisionBar();
        if (m.ok === false && m.message) meta(m.message, 'err');
        break;

      case 'revisions_error':
        revBusy = false;
        revTrackBusy = false;
        meta(m.message || T.revFailed, 'err');
        renderRevSwitch();
        renderRevisionBar();
        // 宿主说失败，页面这份状态可能已经过期，拉一次真值
        post({ type: 'revisions_get' });
        break;

      case 'attachments':
        attachments = (m.items || []).slice();
        renderComposerHeader();
        break;

      case 'attach_ok':
        attachments.push(m.item || { id: m.id, name: m.name, chars: m.chars });
        renderComposerHeader();
        meta('已附加 ' + m.name + '（' + m.chars + ' 字符）。'
          + '要它读内容就说一声，或者直接提问。');
        break;

      case 'attach_removed':
        attachments = attachments.filter(function (a) { return a.id !== m.id; });
        renderComposerHeader();
        break;

      case 'attach_cleared':
        attachments = [];
        renderComposerHeader();
        break;

      case 'attach_error':
        meta(m.message || '附加失败', 'err');
        break;

      case 'chat_reply':
        if (pending) settleAssistant(m);
        else bubble('assistant', m.text || '（模型没有返回内容）');

        /* 部分采用：答复被截断 + 这一轮真有写批 → 才弹卡片。
           两个条件缺一不可：没写批的截断只是半句话，没有「可放弃的改动」。 */
        var warns = m.warnings || [];
        var batches = m.write_batches || [];
        activePartial = (warns.indexOf('truncated') >= 0 && batches.length > 0)
          ? { blocks: m.applied_ops || batches.length, ids: batches.slice() }
          : null;
        renderComposerHeader();

        if (typeof m.tool_calls === 'number') {
          autotestCalls += m.tool_calls;
          if (m.tool_calls > 0) {
            meta(m.tool_calls + ' 次工具调用 / ' + (m.steps || 0) + ' 步 / ' + (m.elapsed_ms || 0) + 'ms');
          }
        }

        finish();
        nextAutotest();
        break;

      case 'chat_busy':
        bubble('assistant', '上一个任务还在跑，等它结束再发。');
        finish();
        break;

      case 'error':
        /* 一步工具都没跑出去 = 这句话根本没到模型手上（401 / 网络断 / 网关 502）。
         * 那种失败要在**用户那句话**下面说清并给重试；跑过工具之后再失败是另一回事——
         * 消息已经送到了，只是中途断了，标"未发送"会误导。 */
        var nothingRan = !pending || pending.count === 0;

        if (pending) {
          var failed = pending;
          pending = null;
          failed.thinking.stop();
          failed.wrap.className = 'msg assistant error';
          renderText(failed.md, m.message || '出错了');

          // 一步都没跑成时那行「处理中…」没有内容可收，留着就是一句永远不动的假进度
          if (!failed.count) failed.group.classList.add('hidden');
        } else {
          var err = bubble('assistant', m.message || '出错了');
          err.className = 'msg assistant error';
        }

        if (nothingRan) markUndelivered(lastUserEl, lastUserText);

        activePartial = null;
        renderComposerHeader();
        dotEl.className = 'dot off';
        finish();

        // 失败轮次不进历史（模型看到自己"说了但没做"会更乱），但自动测试不能卡死
        nextAutotest();
        break;
    }
  });

  /* ── 启动 ── */

  // 握手：拿到宿主信息才把状态点亮，**不先标红**
  post({ type: 'page_ready', href: location.href, ready_state: document.readyState });
  post({ type: 'history_get' });
  post({ type: 'model_get' });

  /* 选区 chip 靠低频轮询更新：不引 COM 事件连接点（STA 重入、卸载时解绑都容易出事），
     也只在空闲时拉——模型跑的那段选区已被 FreezeSelection 钉住，chip 不该跟着乱点变。 */
  setInterval(function () {
    if (!connected || busy) return;
    if (editingInHeader()) return;   // 正在写「加入队列」的指令，别每 1.2s 重绘一次输入框
    post({ type: 'selection_get' });
    if (hostName === 'word') post({ type: 'queue_list' });
  }, 1200);

  if (autotestQueue.length) {
    setTimeout(function () {
      inputEl.value = autotestQueue[0];
      send();
    }, 700);
  }

  // 调试用（OFFICEAI_UI=model）：直接开到模型设置。模态框是浮层，靠人点没法自动化截图。
  if (params.get('ui') === 'model') setTimeout(openModelSettings, 900);

  // 同上：直接展开「＋」菜单和技能面板
  if (params.get('ui') === 'plus') {
    setTimeout(function () {
      togglePlus();
      document.getElementById('btn-skills').click();
    }, 900);
  }

  setTimeout(function () {
    if (!connected) menuInfoEl.textContent = '未连接到宿主';
  }, 4000);
})();
