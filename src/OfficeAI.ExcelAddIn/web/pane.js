(function () {
  'use strict';

  var wv = window.chrome && window.chrome.webview;
  var $ = function (id) { return document.getElementById(id); };

  function set(id, text, cls) {
    var el = $(id);
    el.textContent = text;
    el.className = 'v' + (cls ? ' ' + cls : '');
  }

  function post(obj) { if (wv) wv.postMessage(obj); }

  var boomSent = false;
  var errorShown = false;

  function coreProbe() { post({ type: 'core_probe' }); }

  function chatProbe() { post({ type: 'chat_probe' }); }

  function toolProbe() { post({ type: 'tool_probe' }); }

  function opsProbe() { post({ type: 'ops_probe' }); }

  function ops2Probe() { post({ type: 'ops2_probe' }); }

  function writeProbe() { post({ type: 'write_probe' }); }

  function boomOnce() {
    if (boomSent) return;
    boomSent = true;
    post({ type: 'throw_request' });
  }

  if (wv) {
    wv.addEventListener('message', function (ev) {
      var m = ev.data || {};
      switch (m.type) {
        case 'host_hello':
          set('host', m.host + ' / ' + m.tfm, 'ok');
          break;

        case 'core_probe_result':
          var pass = m.has_eight_rules && m.has_context && m.snake_case &&
                     m.journal_records === 2 && m.undo_ops === 2 &&
                     m.undo_reverse_address === 'A2' && m.core_log_written;
          set('coreState', pass ? '全部通过' : '有失败项', pass ? 'ok' : 'bad');
          set('prompt', m.prompt_length + ' / ' + (m.has_eight_rules ? '有' : '无'),
              m.has_eight_rules ? 'ok' : 'bad');
          set('json', m.snake_case ? 'ok' : 'bad', m.snake_case ? 'ok' : 'bad');
          set('journal', m.journal_records + ' / ' + m.undo_ops);
          set('reverse', m.undo_reverse_address,
              m.undo_reverse_address === 'A2' ? 'ok' : 'bad');
          set('log', m.core_log_written ? '已写' : '未写',
              m.core_log_written ? 'ok' : 'bad');
          // 自动往下走：模型链路 → 异常兜底，脚本不必点按钮。
          setTimeout(chatProbe, 250);
          break;

        case 'chat_probe_result':
          if (m.skipped) {
            set('chatState', '跳过：' + m.reason, 'bad');
            set('chatMeta', '未配置端点', '');
          } else if (m.ok) {
            set('chatState', '跑通', 'ok');
            // 选区不再由加载项自己读——模型调工具拿到的，所以这里报调用次数更有意义。
            set('chatAddr', (m.tool_calls || 0) + ' 次 / ' + (m.steps || 0) + ' 步');
            set('chatReply', m.reply || '');
            set('chatMeta', (m.elapsed_ms || 0) + 'ms / ' + (m.source || '') + ' / ' + (m.model || ''));
          } else {
            set('chatState', '失败：' + (m.reason || ''), 'bad');
            set('chatReply', m.error || '', 'bad');
          }
          // 工具直调：给验收脚本一份原始 detail 去和 COM 读回的值对账
          setTimeout(toolProbe, 250);
          break;

        case 'tool_probe_result': {
          var names = ['read_used_range', 'read_range', 'get_cell_meta', 'get_layout',
                       'check_dirty', 'check_clean'];
          var okCount = 0;
          for (var i = 0; i < names.length; i++) {
            if (m[names[i]] && m[names[i]].ok) okCount++;
          }
          set('toolState', okCount + '/' + names.length + ' 通过',
              okCount === names.length ? 'ok' : 'bad');
          setTimeout(opsProbe, 250);
          break;
        }

        case 'ops_probe_result': {
          // 预演没动 + 真实写入成功 + 覆盖被拦 + 确认后成功 + 形状不符被拒
          var opsOk = m.dry && m.dry.ok && !m.dry_left_a1
            && m.real && m.real.ok
            && m.overwrite_blocked && !m.overwrite_blocked.ok
            && m.overwrite_confirmed && m.overwrite_confirmed.ok
            && m.shape_mismatch && !m.shape_mismatch.ok;
          set('opsState', opsOk ? '5/5 通过' : '有失败', opsOk ? 'ok' : 'bad');
          setTimeout(ops2Probe, 250);
          break;
        }

        case 'ops2_probe_result': {
          var o2ok = m.conditional && m.conditional.ok
            && m.filter && m.filter.ok
            && m.pivot && m.pivot.ok
            && m.pivot_bad_field && !m.pivot_bad_field.ok;
          set('ops2State', o2ok ? '4/4 通过' : '有失败', o2ok ? 'ok' : 'bad');
          setTimeout(writeProbe, 250);
          break;
        }

        case 'write_probe_result': {
          // 判据是 COM 读回的 H1，不是模型的自述
          var wrote = (m.h1_value || '') === '测试通过';
          set('writeState', m.skipped ? '跳过' : (wrote ? '已写入' : '未写入'),
              m.skipped ? 'bad' : (wrote ? 'ok' : 'bad'));
          set('writeMeta', (m.tool_calls || 0) + ' 次工具 / ' + (m.steps || 0) + ' 步 / '
              + (m.elapsed_ms || 0) + 'ms');
          setTimeout(boomOnce, 250);
          break;
        }

        case 'error':
          if (errorShown) return;
          errorShown = true;
          var box = $('errbox');
          box.style.display = 'block';
          box.textContent = m.message + '\n' + (m.stack || '');
          set('boomState', '已兜住，只弹一次', 'ok');
          break;

        default:
          break;
      }
    });
  }

  $('rerun').addEventListener('click', coreProbe);
  $('boom').addEventListener('click', boomOnce);

  window.addEventListener('load', function () {
    set('href', location.href, '');
    post({
      type: 'page_ready',
      href: location.href,
      ready_state: document.readyState,
      user_agent: navigator.userAgent
    });
    setTimeout(coreProbe, 250);
  });
})();
