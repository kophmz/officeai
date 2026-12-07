/**
 * render.js 的判据。跑法：node tools\devtools\test-render.mjs
 *
 * 为什么值得单独测：答复气泡现在走 innerHTML，一旦渲染错就是满屏乱码或者一条注入口子。
 * 这两件事都不能靠"点一下看看"发现——前者只在特定文本上出现，后者根本不显示。
 */
import { readFileSync } from 'node:fs';
import { createContext, runInContext } from 'node:vm';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';

const here = dirname(fileURLToPath(import.meta.url));
const file = join(here, '../../src/OfficeAI.ExcelAddIn/web/render.js');

const sandbox = { module: { exports: {} }, console };
sandbox.globalThis = sandbox;
runInContext(readFileSync(file, 'utf8'), createContext(sandbox), { filename: 'render.js' });

const { render, escapeHtml, quoteSheet } = sandbox.module.exports;

let failed = 0;

function check(name, ok, detail = '') {
  console.log((ok ? '  ok   ' : '  FAIL ') + name + (detail ? ' | ' + detail : ''));
  if (!ok) failed += 1;
}

// 1) 基本链接
const basic = render('问题在 [C42](sheetnav://C42) 这格');
check('nav_basic',
  basic.includes('<a class="nav" data-nav="C42"') && basic.includes('>C42</a>'),
  basic);

// 2) 跨表链接 + 带空格的表名要加引号
const cross = render('[汇总!B2:D9](sheetnav://%E6%B1%87%E6%80%BB!B2:D9)');
check('nav_cross_sheet', cross.includes('data-nav="汇总!B2:D9"'), cross);

check('quote_space', quoteSheet('My Summary!B2') === "'My Summary'!B2", quoteSheet('My Summary!B2'));
check('quote_plain', quoteSheet('Sheet1!B2') === 'Sheet1!B2', quoteSheet('Sheet1!B2'));
check('quote_already', quoteSheet("'My Sheet'!B2") === "'My Sheet'!B2");
check('quote_paren', quoteSheet('Sheet1 (2)!B2') === "'Sheet1 (2)'!B2", quoteSheet('Sheet1 (2)!B2'));

// 3) 一条答复里多个链接互不干扰
const many = render('看 [C42](sheetnav://C42)、[D15](sheetnav://D15) 和 [F88](sheetnav://F88)');
check('nav_many', (many.match(/class="nav"/g) || []).length === 3, many);

// 4) 表格内容里的尖括号必须被转义（这是不用 markdown 库的全部理由）
const danger = render('<img src=x onerror=alert(1)>');
check('escape_tags', !danger.includes('<img') && danger.includes('&lt;img'), danger);

// 5) 伪装成链接的注入：label 和地址里带引号 / 尖括号
const inject = render('[<script>x</script>](sheetnav://A1')
  + render('[" onmouseover="alert(1)](sheetnav://A1)');
check('escape_label', !inject.includes('<script'), inject);
check('escape_attr', !inject.includes('onmouseover="alert'), inject);

// 6) 不是 sheetnav 的 markdown 链接原样当文本（不认别的协议）
const other = render('[点我](https://evil.example.com)');
check('other_link_is_text', !other.includes('<a ') && other.includes('[点我]'), other);

// 7) 残缺语法不崩、原样显示
check('broken_link', render('[C42](sheetnav://').includes('[C42](sheetnav://'));
check('empty', render('') === '' && render(null) === '');

// 8) 换行保留（气泡靠 CSS white-space 处理，渲染器不许吃换行）
check('keeps_newlines', render('第一行\n第二行').includes('\n'));

// 9) 转义函数本身
check('escape_all',
  escapeHtml(`&<>"'`) === '&amp;&lt;&gt;&quot;&#39;',
  escapeHtml(`&<>"'`));

console.log();
console.log(failed === 0 ? 'render.js 测试：全部通过' : `render.js 测试：${failed} 条失败`);
process.exit(failed === 0 ? 0 : 1);
