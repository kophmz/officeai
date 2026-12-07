/* 假宿主：只为无头截图服务，不参与产品构建。
 * 场景由 location.hash 选：error-nostep / error-afterstep / truncated / word-empty /
 * applied / undo-refused / scope-excel / scope-column / scope-word / attachments /
 * queue-word / queue-add / queue-collapsed / queue-send /
 * toolbar / toolbar-rollback / rollback-stale / history-rollback。
 * 放在 app.js 之前加载，这样 app.js 启动时 window.chrome.webview 已经在了。 */
(function () {
  var listeners = [];
  var chats = 0;
  var scenario = (location.hash || '#error-nostep').slice(1);

  /* 选区 / 附件回包的形状与 C# 的 DescribeSelection / Attachments.ToJson 一致：
     真宿主只给事实，中文由页面 T 表生成。 */
  var SCOPES = {
    'scope-excel': {
      type: 'selection', host: 'excel', has: true, a1: 'B2:D9', rows: 8, cols: 3,
      clamped: false, column_names: [], sheet: 'Sheet1'
    },
    // 选区预设：chip 下方挂预设指令按钮
    'scope-presets': {
      type: 'selection', host: 'excel', has: true, a1: 'B2:D9', rows: 8, cols: 3,
      clamped: false, column_names: [], sheet: 'Sheet1'
    },
    // ADR-054：普通发送也要把「发出那一刻」的快照交给宿主存进历史
    'meta-send': {
      type: 'selection', host: 'excel', has: true, a1: 'B2:D9', rows: 8, cols: 3,
      clamped: false, column_names: [], sheet: 'Sheet1'
    },
    'scope-column': {
      type: 'selection', host: 'excel', has: true, a1: 'B1:B24', rows: 24, cols: 1,
      clamped: true, column_names: ['金额'], sheet: 'Sheet1'
    },
    'scope-word': {
      type: 'selection', host: 'word', has: true, chars: 128,
      // chars 故意大于预览文本长度：页面要在截断处补「…」，别让读者以为全文就这些
      text: ('用户选中的这段文字用来验收 400 字预览：' + new Array(31).join('甲乙丙丁')).slice(0, 100),
      start: 12, end: 140
    }
  };
  var ATT_ITEMS = [
    { id: 'att-0001', name: '季度数据.csv', chars: 12040 },
    { id: 'att-0002', name: '会议纪要.md', chars: 860 }
  ];
  var scopeCleared = false;

  /* 编辑队列（ADR-052）：形状与 WordEditQueue.State 一致，中文由页面 T 表出。
     queue-word 里第 3 条锚点失效，用来验「原文已被删除」和发送条数。 */
  function qItem(qid, paragraph, instruction, alive) {
    return {
      qid: qid, bookmark: '__aiq_' + qid, instruction: instruction,
      captured_text: '第 ' + paragraph + ' 段的原文摘录，圈选时拍下的快照',
      text: alive ? '第 ' + paragraph + ' 段的原文摘录' : '第 ' + paragraph + ' 段的原文摘录，圈选时拍下的快照',
      paragraph: paragraph, alive: alive, sendable: alive
    };
  }
  var QUEUE_ITEMS = {
    'queue-word': [qItem(1, 3, '改成过去时', true), qItem(2, 12, '扩写到 200 字', true),
                   qItem(3, 7, '表头加粗', false)],
    'queue-collapsed': [qItem(1, 2, '改第一处', true), qItem(2, 5, '改第二处', true),
                        qItem(3, 9, '改第三处', true), qItem(4, 14, '改第四处', true)],
    'queue-send': [qItem(1, 3, '改成过去时', true), qItem(2, 12, '扩写到 200 字', true)],
    'queue-add': []
  };
  var queueState = null;

  /* 修订（ADR-053）：形状与 WordRevisions.State 一致——宿主只给 kind / 段落号 / 摘录，
     中文标签与配色由页面 T 表决定。三种 kind 各一条，用来看标签配色与删除的删改线。 */
  var REV_ITEMS = [
    { index: 1, type: 1, kind: 'insert', author: 'OfficeAI', date: '2026-11-11 12:00',
      text: '这一段是新加的说明：季度口径以开票日为准。', paragraph: 3 },
    { index: 2, type: 2, kind: 'delete', author: 'OfficeAI', date: '2026-11-11 12:00',
      text: '原来那句过时的表述', paragraph: 3 },
    { index: 3, type: 3, kind: 'format', author: 'OfficeAI', date: '2026-11-11 12:00',
      text: '第二段标题', paragraph: 9 }
  ];
  var revItems = null;
  var revTrack = false;

  function revNow() {
    if (revItems === null) {
      revTrack = scenario.indexOf('revisions-') === 0;
      revItems = scenario.indexOf('revisions-') === 0 ? REV_ITEMS.slice() : [];
      // 条数多时宿主不报段号（paragraph=0），页面这一栏就该是空的
      if (scenario === 'revisions-nopara') {
        revItems = revItems.map(function (i) {
          var copy = Object.assign({}, i);
          copy.paragraph = 0;
          return copy;
        });
      }
    }
    return revItems;
  }

  function emitRevs(extra) {
    var items = revNow();
    var payload = {
      type: 'revisions', ok: true, action: 'get', track: revTrack,
      total: items.length, returned: items.length, truncated: false,
      max: 200, items: items.slice()
    };
    if (extra) Object.keys(extra).forEach(function (k) { payload[k] = extra[k]; });
    later(payload, 20);
  }

  function queueNow() {
    if (!queueState) queueState = (QUEUE_ITEMS[scenario] || []).slice();
    return queueState;
  }

  function emitQueue() {
    var items = queueNow();
    later({
      type: 'queue', items: items.slice(), count: items.length, max: 10,
      sendable: items.filter(function (i) { return i.sendable; }).length
    }, 20);
  }

  window.chrome = window.chrome || {};
  window.chrome.webview = {
    postMessage: function (msg) { onUp(msg); },
    addEventListener: function (type, fn) { if (type === 'message') listeners.push(fn); }
  };

  function emit(obj) {
    listeners.forEach(function (fn) { fn({ data: obj }); });
  }

  function later(obj, ms) { setTimeout(function () { emit(obj); }, ms || 30); }

  window.__up = window.__up || [];

  function onUp(msg) {
    window.__up.push(msg.type);
    // 原始上行（ADR-064 的开关断言要看 on 的取值，光有 type 不够）
    window.__upMsg = window.__upMsg || [];
    window.__upMsg.push(msg);
    // ADR-054：把 chat 的原始上行留下来，让无头断言能核「快照真的发出去了」
    if (msg.type === 'chat') window.__lastChat = msg;
    if (msg.type === 'page_ready') {
      var isWord = scenario === 'word-empty' || scenario === 'scope-word'
        || scenario.indexOf('queue-') === 0 || scenario.indexOf('revisions-') === 0;
      /* 停靠（ADR-060/061）：默认停右侧；`pane-left` 停左侧。
       * `pane-nomove-host` 是**兜底路径**：宿主握手就说自己不能换侧（老宿主 / 真不支持），
       * 页面据此不摆那颗按钮。Word 与 Excel 实测都**支持**换侧，所以它不是任何一个宿主的现状。 */
      var hello = { type: 'host_hello', host: isWord ? 'word' : 'excel', tfm: 'net472',
                    pane_side: scenario === 'pane-left' ? 'left' : 'right' };
      if (scenario === 'pane-nomove-host') {
        hello.pane_side_movable = false;
      }
      /* 启动行为（ADR-064）：auto_open 是宿主读盘的**真值**，页面照它显示开关。
       * 默认给关（产品出厂状态）；`auto-open-on` 验"开"的显示；
       * `auto-open-fail` 初始是开，点一下会发 on=false，而宿主写失败仍回 true ——
       * 用于断言"页面不许自己先改成新状态"。 */
      hello.auto_open = scenario === 'auto-open-on' || scenario === 'auto-open-fail';
      later(hello);
      return;
    }

    /* 开关请求：回的是"写盘之后读回来"的值。`auto-open-fail` 模拟写不进去——
     * 页面必须保持旧状态、不许自己先改成新状态。 */
    if (msg.type === 'pane_auto_open') {
      var applied = scenario === 'auto-open-fail' ? !msg.on : msg.on;
      later({ type: 'pane_auto_open', on: applied }, 20);
      return;
    }

    /* 换侧请求：假 Excel 宿主支持；`pane-unsupported` 模拟"设了但被静默忽略"，
     * 页面据此要藏掉按钮、并且提示只说一次。 */
    if (msg.type === 'pane_side') {
      later({ type: 'pane_side', side: scenario === 'pane-unsupported' ? 'unsupported' : msg.side,
              requested: msg.side }, 20);
      return;
    }

    if (msg.type === 'history_get') {
      if (scenario === 'partial-adopt' || scenario === 'partial-discard') {
        /* 部分采用卡片：截断 + 本轮已有写批，两个条件缺一不可。 */
        later({ type: 'history', turns: [], rollbacks: {} }, 20);
        later({
          type: 'chat_reply',
          text: '这一段写了一半……（回复因长度限制被截断，内容可能不完整。）',
          ok: true,
          warnings: ['truncated'],
          write_batches: ['word-host-partial-1'],
          applied_ops: 3,
          trace: []
        }, 200);
        return;
      }
      if (scenario === 'history-chips') {
        /* 历史气泡的只读快照（ADR-054）：jsonl 里存了什么，重开面板就得回显什么。
           三块一起给，顺带确认它们**只挂在 user 气泡**上。 */
        later({
          type: 'history',
          turns: [
            {
              role: 'user', content: '把选中的这块改成过去时', ts: '2026-11-11T03:20:00.000Z',
              meta: {
                scope: { host: 'excel', a1: 'B2:D9', rows: 8, cols: 3 },
                attachments: [{ id: 'f1', name: '报价.xlsx' }, { id: 'f2', name: '说明.txt' }],
                queue: [
                  { paragraph: 2, instruction: '改成过去时' },
                  { paragraph: 5, instruction: '扩写到 200 字' }
                ]
              }
            },
            { role: 'assistant', content: '改好了，选区里的内容已按过去时重写。', ts: '2026-11-11T03:20:06.000Z' }
          ],
          rollbacks: {}
        }, 20);
        return;
      }
      if (scenario === 'history-rollback') {
        /* 历史气泡也要能挂「回滚」（ADR-054）：凭据在盘上，面板重开还在。
           第 0 轮有回退点、第 1 轮没有——恰好验「只挂该挂的」。 */
        later({
          type: 'history',
          turns: [
            { role: 'user', content: '把第三段改成过去时', ts: '2026-11-11T03:20:00.000Z' },
            { role: 'assistant', content: '改好了，第三段现在是过去时。', ts: '2026-11-11T03:20:06.000Z' },
            { role: 'user', content: '再把表格标题加粗', ts: '2026-11-11T03:24:00.000Z' },
            { role: 'assistant', content: '表格标题已经加粗。', ts: '2026-11-11T03:24:05.000Z' }
          ],
          rollbacks: { '0': { turn: 0, host: 'word' } }
        }, 20);
        return;
      }
      later({ type: 'history', turns: [] });
      return;
    }

    /* 复制兜底（ADR-054）：页面拿不到 clipboard 才会发这条，宿主不需要回话 */
    if (msg.type === 'copy') { return; }

    /* 回滚（ADR-054）：真宿主按回退点退一整轮；拒绝原因走 skipped[].message，
       和撤销一个形状——页面那边只用一套读法。 */
    if (msg.type === 'rollback') {
      if (scenario === 'rollback-stale') {
        later({
          type: 'rollback_done', ok: false, turn: msg.turn, undone: 0,
          message: '这一轮之后文档又被改过，再回滚会把后来的改动一起退掉',
          skipped: [{ message: '这一轮之后文档又被改过，再回滚会把后来的改动一起退掉' }]
        }, 150);
        return;
      }
      later({ type: 'rollback_done', ok: true, turn: msg.turn, undone: 1, skipped: [] }, 150);
      return;
    }

    /* composer 头部的两条消息通道（ADR-051）：selection_get 低频轮询、attach_list 握手时拉一次。 */
    if (msg.type === 'selection_get') {
      if (scopeCleared) {
        later({ type: 'selection', host: 'word', has: false, chars: 0, text: '', start: 0, end: 0 }, 20);
      } else if (SCOPES[scenario]) {
        later(SCOPES[scenario], 20);
      } else if (scenario.indexOf('queue-') === 0) {
        later(SCOPES['scope-word'], 20);
      }
      return;
    }
    if (msg.type === 'selection_clear') {
      scopeCleared = true;
      later({ type: 'selection', host: 'word', has: false, chars: 0, text: '', start: 0, end: 0 }, 20);
      return;
    }
    if (msg.type === 'attach_list') {
      later({ type: 'attachments', items: scenario === 'attachments' ? ATT_ITEMS.slice() : [] }, 20);
      return;
    }
    if (msg.type === 'attach_remove') {
      later({ type: 'attach_removed', id: msg.id, ok: true, count: 1 }, 20);
      return;
    }
    if (msg.type === 'attach_clear') { later({ type: 'attach_cleared' }, 20); return; }

    /* 编辑队列（ADR-052）：真宿主的 queue_* 分支都走 WordEditQueue.Handle 一份代码，
       这里只模拟它的回包形状。 */
    if (msg.type === 'queue_list' || msg.type === 'queue_goto') { emitQueue(); return; }
    if (msg.type === 'queue_add') {
      var items = queueNow();
      var nextQid = items.reduce(function (m, i) { return Math.max(m, i.qid); }, 0) + 1;
      var added = qItem(nextQid, 5, msg.instruction, true);
      items.push(added);
      emitQueue();
      return;
    }
    if (msg.type === 'queue_update') {
      queueNow().forEach(function (i) {
        if (i.qid === msg.qid) i.instruction = msg.instruction;
      });
      emitQueue();
      return;
    }
    if (msg.type === 'queue_remove') {
      queueState = queueNow().filter(function (i) { return i.qid !== msg.qid; });
      emitQueue();
      return;
    }
    if (msg.type === 'queue_clear') { queueState = []; emitQueue(); return; }

    /* 修订（ADR-053）：真宿主三条消息都走 WordRevisions.Handle 一份代码。
       stale 场景模拟「两次点击之间文档被改过」——宿主不照旧索引动手，回最新列表。 */
    if (msg.type === 'revisions_get') { emitRevs(); return; }
    if (msg.type === 'revisions_track') {
      revNow();
      revTrack = !!msg.on;
      emitRevs();
      return;
    }
    if (msg.type === 'revisions_decide') {
      var items = revNow();

      if (scenario === 'revisions-stale') {
        emitRevs({
          ok: false, stale: true,
          message: '第 1 条的原文已经变了，列表已刷新'
        });
        return;
      }

      if (msg.all) {
        revItems = [];
      } else {
        // 每决定一条，后面条目的索引前移——和真宿主一样重新编号
        revItems = items
          .filter(function (i) { return i.index !== msg.index; })
          .map(function (i, n) { i.index = n + 1; return i; });
      }
      emitRevs({ decided: { mode: msg.mode, count: msg.all ? items.length : 1 } });
      return;
    }

    if (msg.type === 'queue_send') {
      var sent = queueNow().filter(function (i) { return i.sendable; });
      queueState = [];
      later({ type: 'queue_started', count: sent.length, items: sent.slice() }, 40);
      later({ type: 'queue', items: [], count: 0, max: 10, sendable: 0 }, 60);
      later({ type: 'chat_reply', text: '这几处都改好了。', ok: true,
              prompt_tokens: 900, completion_tokens: 30, trace: [] }, 240);
      return;
    }

    /* 「撤销」按钮：真实宿主在这里直接调 undo 工具（不经模型），回包只有一个终态。
     * 假宿主照样回，否则页面会永远停在「撤销中…」。 */
    if (msg.type === 'undo') {
      /* undo-refused：真实宿主会拒绝（Word 那批写完之后文档又被编辑过，指纹对不上）。
       * 拒绝理由走 skipped[].message，页面要把它说出来而不是只说"没成功"。 */
      if (scenario === 'undo-refused') {
        later({
          type: 'undo_done', ok: false, undone: 0,
          skipped: [{
            task_id: 'word-host-20261111-113312-0001',
            code: 'invalid_args',
            message: '这批改完之后文档又被编辑过，自动退一步会把你自己的改动一起退掉'
          }]
        }, 150);
        return;
      }
      later({ type: 'undo_done', ok: true, undone: (msg.ids || []).length, skipped: [] }, 150);
      return;
    }

    if (msg.type === 'chat') {
      chats++;

      // retry 场景：第一次失败（一步工具都没跑），重试那次正常答完
      if (scenario === 'error-nostep' || (scenario === 'retry' && chats === 1)) {
        // 一步都没跑：401，模型根本没收到
        later({ type: 'error', message: '模型鉴权失败（401）：请检查 API key' }, 200);
        return;
      }

      if (scenario === 'error-afterstep') {
        // 先跑一步工具，再断线：消息已经送到了，不该标"未发送"
        later({ type: 'step', step: { index: 0, tool: 'read_used_range', title: '读取已用区域', args: 'Sheet1', status: 'running', ms: 0 } }, 80);
        later({ type: 'step', step: { index: 0, tool: 'read_used_range', title: '读取已用区域', args: 'Sheet1', status: 'done', output: '{\n  "rows": 174,\n  "cols": 10\n}', ms: 240 } }, 240);
        later({ type: 'error', message: '网络中断，模型没有回完这一轮' }, 400);
        return;
      }

      if (scenario === 'retry') {
        later({ type: 'step', step: { index: 0, tool: 'read_used_range', title: '读取已用区域', args: 'Sheet1', status: 'running', ms: 0 } }, 60);
        later({
          type: 'chat_reply',
          text: '重试成功：这个表 174 行、10 列。',
          ok: true,
          prompt_tokens: 900,
          completion_tokens: 30,
          trace: [{ index: 0, tool: 'read_used_range', title: '读取已用区域', args: 'Sheet1', status: 'done', output: '{}', ms: 120 }]
        }, 200);
        return;
      }

      /* 消息工具栏（ADR-054）：toolbar 无回退点（只有复制 + 重新生成），
         toolbar-rollback / rollback-stale 带回退点（多一颗回滚）。 */
      if (scenario === 'toolbar' || scenario === 'toolbar-rollback' || scenario === 'rollback-stale') {
        var reply = {
          type: 'chat_reply',
          text: '这一段我按你的要求改成了过去时，另外把重复的两句合并了。',
          ok: true,
          prompt_tokens: 2100,
          completion_tokens: 120,
          applied_ops: 2,
          write_batches: ['word-host-20261111-131500-0001'],
          trace: []
        };
        if (scenario !== 'toolbar') {
          reply.rollback = {
            turn: 0, host: 'word', units: 1,
            ids: ['word-host-20261111-131500-0001'],
            digest: 'abcdef0123456789', chars: 820, paragraphs: 26
          };
        }
        later(reply, 200);
        return;
      }

      if (scenario === 'applied' || scenario === 'undo-refused') {
        // 正常答完，且这一轮真的落了盘：界面要挂「已应用 N 项修改 [撤销]」
        // undo-refused 复用这份回包（区别只在 undo 的回包，见上）
        later({ type: 'step', step: { index: 0, tool: 'apply_ops', title: '写入 3 处', args: 'Sheet1!B2:D4', status: 'running', ms: 0 } }, 60);
        later({ type: 'step', step: { index: 0, tool: 'apply_ops', title: '写入 3 处', args: 'Sheet1!B2:D4', status: 'done', output: '已执行 3 条 op', ms: 180 } }, 180);
        later({
          type: 'chat_reply',
          text: '改好了：B 列合计换成公式、C2:D4 填了新的月度值。',
          ok: true,
          prompt_tokens: 4200,
          completion_tokens: 260,
          // 撤销按钮靠这三项：落了几批、改了几项、覆盖了几项
          applied_ops: 3,
          overwrote: 2,
          write_batches: ['pane-20261111-100000:3'],
          trace: [
            { index: 0, tool: 'apply_ops', title: '写入 3 处', args: 'Sheet1!B2:D4', status: 'done', output: '已执行 3 条 op', ms: 180 }
          ]
        }, 320);
        return;
      }

      // chip 场景：只要一个干净的正常答复，别把截断说明混进截图
      if (SCOPES[scenario] || scenario === 'attachments' || scenario.indexOf('queue-') === 0) {
        later({ type: 'chat_reply', text: '收到，我按这个范围看了一遍。', ok: true,
                prompt_tokens: 1200, completion_tokens: 40, trace: [] }, 200);
        return;
      }

      // truncated：正常答完，但 finish_reason=length（正文里已经带上截断说明）
      later({ type: 'step', step: { index: 0, tool: 'read_range', title: '读取范围', args: 'Sheet1!A1:B2', status: 'running', ms: 0 } }, 60);
      later({ type: 'step', step: { index: 0, tool: 'read_range', title: '读取范围', args: 'Sheet1!A1:B2', status: 'done', output: '{\n  "values": [["月份", "合计"], ["1 月", 1200]]\n}', ms: 180 } }, 180);
      later({
        type: 'chat_reply',
        text: '这个表一共 174 行，其中前 40 行是明细，后面是汇总。要注意的是\n\n（回复因长度限制被截断，内容可能不完整。）',
        ok: true,
        prompt_tokens: 113000,
        completion_tokens: 6800,
        trace: [
          { index: 0, tool: 'read_range', title: '读取范围', args: 'Sheet1!A1:B2', status: 'done', output: '{\n  "values": [["月份", "合计"], ["1 月", 1200]]\n}', ms: 180 }
        ]
      }, 320);
    }
  }
})();
