/**
 * 答复气泡的渲染：**只认一种语法**——`[文本](sheetnav://地址)`。
 *
 * 为什么不引入 markdown 库：单元格内容是不可信数据，模型会把用户表里的文字抄进答复，
 * 完整 markdown 渲染器一开就是一条注入口子（`<img onerror=...>`、`<script>` 全都能进来）。
 * 这里先整体转义，再把唯一认识的那一种链接换成可点元素，除此之外全是文本。
 *
 * 单独成文件的原因：要能用 node 直接测（`tools/devtools/test-render.mjs`）。
 * 窗格逻辑能在假宿主上算出来的，绝不留给人点——渲染错一次就是满屏乱码。
 */
(function (root, factory) {
  var api = factory();

  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.OaRender = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  /** HTML 转义。`'` 也要转：属性值用双引号包，但转义一律做全，少一条判据就多一个口子。 */
  function escapeHtml(text) {
    return String(text == null ? '' : text).replace(/[&<>"']/g, function (ch) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[ch];
    });
  }

  /**
   * 链接语法。文本里不许有换行/右方括号，地址里不许有空白/右括号——
   * 这两条限制是为了"整段答复里恰好有一堆地址"时不会贪婪吞掉前后文。
   */
  var NAV = /\[([^\]\n]{1,120})\]\(sheetnav:\/\/([^)\s]{1,200})\)/g;

  /**
   * 给带空格 / 括号 / 单引号的表名加引号（Excel 的 Go To 解析规矩）。
   * `My Summary!B2` → `'My Summary'!B2`；已经带引号的原样放过。
   */
  function quoteSheet(ref) {
    var text = String(ref == null ? '' : ref).trim();
    var bang = text.lastIndexOf('!');
    if (bang <= 0) return text;

    var sheet = text.slice(0, bang);
    var body = text.slice(bang + 1);

    if (sheet.charAt(0) === "'" || !/[\s'()]/.test(sheet)) return text;

    return "'" + sheet.replace(/'/g, "''") + "'!" + body;
  }

  /** 把 `sheetnav://` 地址解成可以直接给 Range 的地址；认不出就原样返回。 */
  function decodeNav(href) {
    var raw = String(href == null ? '' : href).trim();

    // 链接语法在第一个空格处就断了，所以带空格的表名会以 %20 过来
    try {
      raw = decodeURIComponent(raw);
    } catch (err) {
      // 一个孤零零的 % 不值得把整条引用丢掉
    }

    return quoteSheet(raw);
  }

  /**
   * 答复文本 → 安全 HTML。返回的字符串可以放心塞进 innerHTML：
   * 所有原文都过了 escapeHtml，唯一没转义的是我们自己拼的那几个 `<a>`。
   */
  function render(text) {
    var raw = String(text == null ? '' : text);
    var out = '';
    var last = 0;
    var match;

    NAV.lastIndex = 0;

    while ((match = NAV.exec(raw)) !== null) {
      out += escapeHtml(raw.slice(last, match.index));

      var label = match[1];
      var ref = decodeNav(match[2]);

      // ref 已经过 quoteSheet，但仍是用户/模型给的字符串，属性值必须再转义一次
      out += '<a class="nav" data-nav="' + escapeHtml(ref) + '" title="跳到 ' + escapeHtml(ref) + '">'
        + escapeHtml(label) + '</a>';

      last = match.index + match[0].length;
    }

    out += escapeHtml(raw.slice(last));
    return out;
  }

  /** 从点击事件的目标往上找最近的链接元素。 */
  function navOf(target) {
    var node = target;
    var depth = 0;

    while (node && depth < 6) {
      if (node.getAttribute && node.getAttribute('data-nav')) return node;
      node = node.parentNode;
      depth += 1;
    }

    return null;
  }

  return {
    render: render,
    escapeHtml: escapeHtml,
    quoteSheet: quoteSheet,
    decodeNav: decodeNav,
    navOf: navOf,
  };
});
