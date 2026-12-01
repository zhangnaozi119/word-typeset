/* 功能测试：直接调用在线工具页内嵌的 typesetXml 纯函数 */
const fs = require('fs');
const path = './_site_v2/software/word-typeset/index.html';
const html = fs.readFileSync(path, 'utf8');

// 1. 提取 CFG
const m = /window\.CFG = (\{[\s\S]*?\});\s*<\/script>/.exec(html);
if (!m) throw new Error('CFG not found');
const CFG = JSON.parse(m[1]);
console.log('templates:', CFG.templates.length, '| default:', CFG.default);

// 2. 提取纯函数区（esc ... typesetXml）
const s = html.indexOf('function esc(s)');
const e = html.indexOf('function stamp(){');
if (s < 0 || e < 0) throw new Error('pure function block not found');
const code = html.slice(s, e);
const typesetXml = new Function(code + '\nreturn typesetXml;')();

// 3. 样本 XML
const xml = fs.readFileSync('./sample_document.xml', 'utf8');

// 4. 逐模板跑排版
let failed = 0;
CFG.templates.forEach(function (t) {
  const res = typesetXml(xml, t, {});
  const out = res.xml;
  const okXml = /<\/w:p>/.test(out) && !/<w:pPr>\s*<\/w:pPr>/.test(out);
  const hasFont = /<w:rFonts/.test(out);
  const hasJc = /<w:jc w:val=/.test(out);
  const hasSpacing = /<w:spacing/.test(out);
  const roles = Object.keys(res.counts).length;
  const pass = okXml && hasFont && hasJc && hasSpacing && roles > 0;
  if (!pass) failed++;
  console.log((pass ? 'PASS ' : 'FAIL ') + t.key.padEnd(16) +
    ' roles=' + roles + ' paragraphs=' + res.plan.length +
    ' font=' + hasFont + ' jc=' + hasJc + ' spacing=' + hasSpacing);
  if (t.key === 'long_notice' || t.key === 'academic_paper') {
    console.log('   roles:', JSON.stringify(res.counts));
    console.log('   first:', JSON.stringify(res.plan.slice(0, 3)));
  }
});

// 5. 保存一个输出供 XML 良构性校验
const tpl = CFG.templates.filter(function (t) { return t.key === CFG.default; })[0];
fs.writeFileSync('./_typeset_output.xml',
  typesetXml(xml, tpl, {}).xml, 'utf8');

console.log('\nRESULT:', failed === 0 ? 'ALL OK' : failed + ' FAILURE(S)');
process.exit(failed === 0 ? 0 : 1);
