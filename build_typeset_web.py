# -*- coding: utf-8 -*-
"""生成浏览器端 Word 自动排版工具（单文件 HTML，内嵌 JSZip + 8 套模板配置）。"""
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parent
SRC = Path('C:/kaifa/word文档自动调整格式')
OUT_DIR = ROOT / '_site_v2' / 'software' / 'word-typeset'
OUT_DIR.mkdir(parents=True, exist_ok=True)
OUT = OUT_DIR / 'index.html'

CFG = json.loads((SRC / 'typeset_config.json').read_text(encoding='utf-8'))
JSZIP = (ROOT / '_jszip.min.js').read_text(encoding='utf-8')

# 展开 inherits（ucas_master / ucas_doctor 继承 ucas_thesis）
def expand(t):
    out = dict(t)
    if t.get('inherits'):
        parent = expand(CFG['templates'][t['inherits']])
        for k in ('roles', 'rules', 'page'):
            merged = dict(parent.get(k, {}))
            merged.update(t.get(k, {}) or {})
            out[k] = merged
    return out

templates = [dict(key=k, **expand(v)) for k, v in CFG['templates'].items()]
CFG_JS = json.dumps({'default': CFG.get('default_template', 'long_notice'),
                     'templates': templates}, ensure_ascii=False)

HTML = r'''<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Word 自动排版工作台 · 在线版 · 长脑子</title>
<meta name="description" content="浏览器端 Word 自动排版：8 套模板（公文/论文/报告/通知），上传 docx 直接排版下载，无需安装。">
<link rel="icon" href="data:image/svg+xml,<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 100'><rect width='100' height='100' rx='24' fill='%23002FA7'/><text x='50' y='70' font-size='46' text-anchor='middle' fill='%23fff' font-family='sans-serif' font-weight='bold'>W</text></svg>">
<link rel="stylesheet" href="../../_assets/site.css">
<style>
:root{--accent:#002FA7;--accent-pale:rgba(0,47,167,.08);--ink:#1d232b;--sub:#5b6673;--line:#dfe3e8;--paper:#fff;}
*{box-sizing:border-box}
body{margin:0;background:var(--bg,#fbfaf8);color:var(--ink);font-family:"Noto Sans SC","PingFang SC","Microsoft YaHei",sans-serif;line-height:1.7}
a{color:inherit;text-decoration:none}
.wrap{max-width:1000px;margin:0 auto;padding:0 22px}
.nav{background:var(--bg,#fff);border-bottom:1px solid var(--line);position:sticky;top:0;z-index:9}
.nav .wrap{display:flex;align-items:center;justify-content:space-between;height:58px}
.logo{font-weight:700;letter-spacing:.03em;font-size:16px}.logo-mark{display:inline-grid;place-items:center;width:30px;height:30px;border-radius:8px;background:var(--accent);color:#fff;margin-right:8px}
.nav-links{display:flex;gap:18px;font-size:13px;color:var(--sub)}
.nav-links a:hover{color:var(--accent)}.nav-links a.active{color:var(--accent);font-weight:700}
.nav-tools{display:flex;gap:8px;align-items:center}
.tool,.btn{border:1px solid var(--line);background:var(--bg,#fff);color:var(--ink);border-radius:6px;padding:6px 12px;font-size:12px;cursor:pointer}
.btn{display:inline-block}.btn-primary{background:var(--accent);color:#fff;border-color:var(--accent)}
.btn-primary:hover{opacity:.9}.btn:disabled{opacity:.5;cursor:not-allowed}
.lang-toggle .en{display:none}html[lang="en"] .lang-toggle .zh{display:none}html[lang="en"] .lang-toggle .en{display:inline}
.menu-btn{display:none}
.hero{padding:46px 0 26px;border-bottom:1px solid var(--line);background:linear-gradient(180deg,var(--bg,#fff),transparent)}
.eyebrow{display:inline-block;font-size:11px;letter-spacing:.2em;color:var(--accent);border:1px solid var(--accent);padding:3px 11px;border-radius:3px;margin-bottom:14px}
h1{font-size:32px;margin:0 0 10px;letter-spacing:.02em}
.hero p{color:var(--sub);max-width:700px;margin:0;font-size:14px}
.layout{display:grid;grid-template-columns:1fr 1fr;gap:22px;padding:28px 0 40px}
@media(max-width:860px){.layout{grid-template-columns:1fr}.nav-links{display:none}.menu-btn{display:inline-block}}
.card{background:var(--bg,#fff);border:1px solid var(--line);border-radius:12px;padding:22px;box-shadow:0 2px 12px rgba(20,30,40,.03)}
.card h2{font-size:17px;margin:0 0 14px;color:var(--ink)}
label{display:block;font-size:12px;color:var(--sub);margin:12px 0 6px}
select,input[type=text]{width:100%;padding:10px 12px;border:1px solid var(--line);border-radius:7px;background:var(--bg,#fff);color:var(--ink);font-size:14px}
.drop{border:2px dashed var(--line);border-radius:10px;min-height:190px;display:grid;place-items:center;text-align:center;padding:20px;margin-top:14px;cursor:pointer;transition:.2s;color:var(--sub)}
.drop.over{border-color:var(--accent);background:var(--accent-pale)}
.drop .big{font-size:34px;display:block;margin-bottom:8px}
.drop b{color:var(--ink);display:block;font-size:14px;margin-bottom:4px}
.drop small{font-size:12px}
.tpl-note{font-size:12px;color:var(--sub);background:var(--accent-pale);border-left:3px solid var(--accent);padding:10px 12px;border-radius:0 6px 6px 0;margin-top:14px;line-height:1.8}
.opts{display:flex;flex-wrap:wrap;gap:14px;margin-top:12px;font-size:12px;color:var(--sub)}
.opts label{display:inline-flex;align-items:center;gap:6px;margin:0}
.status{margin-top:16px;font-size:13px;line-height:1.9}
.status .ok{color:#0f8a71}.status .err{color:#c94148}
.progress{height:6px;background:var(--line);border-radius:4px;overflow:hidden;margin-top:8px;display:none}
.progress i{display:block;height:100%;width:0;background:var(--accent);transition:width .25s}
.report{margin-top:14px;font-size:12px;color:var(--sub);max-height:230px;overflow:auto;border-top:1px solid var(--line);padding-top:12px;display:none}
.report table{width:100%;border-collapse:collapse;font-size:12px}
.report th,.report td{border:1px solid var(--line);padding:4px 8px;text-align:left}
.report th{background:var(--accent-pale);color:var(--ink)}
.footer{padding:30px 0 50px;border-top:1px solid var(--line);color:var(--sub);font-size:12px;text-align:center}
.footer a{color:var(--accent)}
.pill{display:inline-block;padding:2px 9px;border:1px solid var(--line);border-radius:10px;font-size:11px;margin:2px 4px 2px 0;color:var(--sub)}
</style>
</head>
<body>
<nav class="nav"><div class="wrap">
  <a class="logo" href="../../index.html"><span class="logo-mark">脑</span><span>长脑子<small data-i18n="site_sub">CHANGNAOZI · PERSONAL SITE</small></span></a>
  <div class="nav-links">
    <a href="../../index.html" data-i18n="nav_home">首页</a><a href="../../brain/index.html" data-i18n="nav_website">网站</a>
    <a href="../../books/index.html" data-i18n="nav_books">书库</a>
    <a href="../../knowledge/index.html" data-i18n="nav_knowledge">知识库</a><a href="../index.html" class="active" data-i18n="nav_software">软件</a>
    <a href="../../hardware/index.html" data-i18n="nav_hardware">硬件</a><a href="../../business/index.html" data-i18n="nav_business">思路</a>
  </div>
  <div class="nav-tools"><button class="tool" data-theme-toggle>☾ 深色</button>
    <button class="tool lang-toggle" data-lang-toggle aria-label="Switch to English"><span class="zh">EN</span><span class="en">中</span></button>
    <button class="menu-btn" data-menu aria-label="menu">☰</button></div>
</div></nav>

<div class="hero"><div class="wrap">
  <span class="eyebrow" data-i18n="eyebrow">在线工具 · Word</span>
  <h1 data-i18n="h1">Word 自动排版工作台</h1>
  <p data-i18n="lead">上传 Word 文档，选择模板，浏览器内直接完成排版并下载新版。8 套规范：公文、论文、报告、通知——无需安装、文件不上传服务器。</p>
  <p style="margin-top:16px"><a class="btn" href="https://github.com/zhangnaozi119/word-typeset" target="_blank" rel="noopener" data-i18n="src_top">查看在线工具的源码 →</a></p>
</div></div>

<section class="wrap"><div class="layout">
  <div class="card">
    <h2 data-i18n="s1">① 选择排版规范</h2>
    <label for="tpl" data-i18n="l_tpl">模板</label>
    <select id="tpl"></select>
    <div class="tpl-note" id="tplNote"></div>
    <label data-i18n="l_scope">处理范围</label>
    <div class="opts">
      <label><input type="checkbox" id="optKeepCover" checked><span data-i18n="opt_cover">保留封面与原样式</span></label>
      <label><input type="checkbox" id="optNumbering" checked><span data-i18n="opt_num">自动编号跟随正文</span></label>
      <label><input type="checkbox" id="optReport" checked><span data-i18n="opt_report">显示段落角色预览</span></label>
    </div>
  </div>
  <div class="card">
    <h2 data-i18n="s2">② 上传并排版</h2>
    <div class="drop" id="drop">
      <div><span class="big">📄</span><b data-i18n="drop1">拖入 Word 文件或点击选择</b><small data-i18n="drop2">支持 .docx（.doc 需先另存为 .docx）</small></div>
    </div>
    <input type="file" id="file" accept=".docx" hidden>
    <div class="status" id="status"></div>
    <div class="progress" id="prog"><i></i></div>
    <div class="report" id="report"></div>
  </div>
</div></section>

<section class="wrap"><div class="card" style="margin-bottom:20px">
  <h2 data-i18n="s3">完整版 · 本地工作台</h2>
  <p class="muted" style="font-size:13px" data-i18n="s3d">在线版实现核心排版（字体/字号/加粗/对齐/缩进/行距/页边距）。完整版额外支持 .doc→.docx 转换、页码与目录域、文件夹监视模式与自定义模板编辑，下载解压后运行启动器即可（需本机已安装 Python）。</p>
  <div style="margin-top:14px"><a class="btn btn-primary" href="word-typeset-toolkit.zip" download data-i18n="gh">下载完整工具包（.zip） ↓</a> <a class="btn" href="https://github.com/zhangnaozi119/word-typeset" target="_blank" rel="noopener" data-i18n="gh2">查看源码 →</a></div>
  <div style="margin-top:12px" id="tplList"></div>
</div></section>

<div class="footer"><div class="wrap"><span data-i18n="foot">长脑子 · 软件模块 · 所有处理均在本机浏览器完成</span></div></div>

<script>/*JSZIP_PLACEHOLDER*/</script>
<script>
window.CFG = /*CFG_PLACEHOLDER*/;
</script>
<script>
(function(){
  'use strict';
  var I18N={
    zh:{eyebrow:'在线工具 · Word',h1:'Word 自动排版工作台',lead:'上传 Word 文档，选择模板，浏览器内直接完成排版并下载新版。8 套规范：公文、论文、报告、通知——无需安装、文件不上传服务器。',s1:'① 选择排版规范',l_tpl:'模板',l_scope:'处理范围',opt_cover:'保留封面与原样式',opt_num:'自动编号跟随正文',opt_report:'显示段落角色预览',s2:'② 上传并排版',drop1:'拖入 Word 文件或点击选择',drop2:'支持 .docx（.doc 需先另存为 .docx）',s3:'完整版 · 本地工作台',s3d:'在线版实现核心排版（字体/字号/加粗/对齐/缩进/行距/页边距）。完整版额外支持 .doc→.docx 转换、页码与目录域、文件夹监视模式与自定义模板编辑，下载解压后运行启动器即可（需本机已安装 Python）。',gh:'下载完整工具包（.zip） ↓',gh2:'查看源码 →',foot:'长脑子 · 软件模块 · 所有处理均在本机浏览器完成',ready:'就绪 · 等待文件',reading:'读取文档…',classifying:'识别段落角色…',styling:'写入样式…',packing:'打包文档…',done:'排版完成',fail:'排版失败',dl:'下载排版结果',err_empty:'文件是空的（0 字节），请确认文件已完整保存后重试。',err_ole:'这是旧版 .doc 或受密码保护的 Word 文档，浏览器无法直接读取。请在 WPS / Word 中「另存为 .docx」（若已加密请先去掉密码）再上传。',err_notzip:'这个文件的扩展名虽是 .docx，但内容不是 Word 文档（可能是改名后的其它文件）。请用 Word / WPS 打开后重新另存为 .docx。',err_nodoc:'这个压缩包里没有 word/document.xml，不是 Word 文档（可能是 .xlsx / .pptx 改了后缀）。请确认文件类型。',err_corrupt:'文件已损坏或不完整，无法解析。请重新下载/导出该文档后再试。',roles:'段落角色分布',tplinfo:'依据',desc:'说明',src_top:'查看在线工具的源码 →'},
    en:{eyebrow:'Online tool · Word',h1:'Word Auto Typeset',lead:'Upload a Word document, pick a template, and typeset it right in your browser. Eight standards: official documents, theses, reports, notices — no install, no server upload.',s1:'① Pick a standard',l_tpl:'Template',l_scope:'Scope',opt_cover:'Keep cover and original styles',opt_num:'Auto numbering follows body',opt_report:'Show paragraph role preview',s2:'② Upload & typeset',drop1:'Drop a Word file or click to select',drop2:'Supports .docx (save .doc as .docx first)',s3:'Full version · Local workbench',s3d:'The online version covers core typesetting (font, size, bold, alignment, indent, line spacing, margins). The full version adds .doc→.docx conversion, page numbers and TOC fields, folder-watch mode and editable templates — download, unzip and run the launcher (Python required).',gh:'Download full toolkit (.zip) ↓',gh2:'View source →',foot:'Chang Naozi · Software · All processing stays in your browser',ready:'Ready · waiting for a file',reading:'Reading document…',classifying:'Classifying paragraphs…',styling:'Writing styles…',packing:'Packing document…',done:'Typeset complete',fail:'Typeset failed',dl:'Download result',err_empty:'The file is empty (0 bytes). Make sure it was saved completely and try again.',err_ole:'This is a legacy .doc or a password-protected Word file, which the browser cannot read directly. Open it in Word / WPS and "Save As .docx" (remove the password first), then upload again.',err_notzip:'The file ends with .docx but is not a Word document (likely another file type renamed). Open it in Word / WPS and re-save as .docx.',err_nodoc:'This archive has no word/document.xml, so it is not a Word document (maybe an .xlsx / .pptx with a changed extension).',err_corrupt:'The file is corrupted or incomplete and cannot be parsed. Re-export the document and try again.',roles:'Paragraph role distribution',tplinfo:'Based on',desc:'Description',src_top:'View the source of this online tool →'}
  };
  function lang(){ try{return document.documentElement.getAttribute('lang')==='en'?'en':'zh';}catch(e){return 'zh';} }
  function tr(k){ return I18N[lang()][k]||I18N.zh[k]||k; }
  function applyI18n(){ document.querySelectorAll('[data-i18n]').forEach(function(el){ var v=tr(el.getAttribute('data-i18n')); if(v)el.textContent=v; }); renderTpl(); }
  document.addEventListener('langchange',applyI18n);

  var tplSel=document.getElementById('tpl'), tplNote=document.getElementById('tplNote'),
      drop=document.getElementById('drop'), fileInput=document.getElementById('file'),
      status=document.getElementById('status'), prog=document.getElementById('prog'),
      report=document.getElementById('report');

  function renderTpl(){
    var def=window.CFG.default, ts=window.CFG.templates;
    var opts=ts.map(function(t){
      var name=lang()==='en'?(t.name_en||t.name||t.title||t.key):(t.name||t.title||t.key);
      return '<option value="'+t.key+'">'+name+'</option>';
    }).join('');
    tplSel.innerHTML=opts;
    tplSel.value=def;
    showTplNote();
    var list=document.getElementById('tplList');
    list.innerHTML=ts.map(function(t){
      var name=lang()==='en'?(t.name_en||t.name||t.key):(t.name||t.key);
      var src=t.source||t.basis||'';
      return '<span class="pill">'+name+(src?' · '+src:'')+'</span>';
    }).join('');
  }
  function showTplNote(){
    var t=window.CFG.templates.filter(function(x){return x.key===tplSel.value;})[0];
    if(!t){tplNote.textContent='';return;}
    var desc=t.desc||'';
    var basis=t.basis||t.source||'';
    tplNote.innerHTML='<b>'+tr('tplinfo')+'：</b>'+(basis||'—')+(desc?'<br><b>'+tr('desc')+'：</b>'+desc:'');
  }
  tplSel.addEventListener('change',showTplNote);

  function setStatus(msg,cls){ status.innerHTML='<span class="'+(cls||'')+'">'+msg+'</span>'; }
  function setProg(p){ prog.style.display='block'; prog.firstChild.style.width=p+'%'; }
  function hideProg(){ prog.style.display='none'; }

  // ---- OOXML helpers ----
  var NS='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  function q(tag){ return tag; } // 文档已声明 w 前缀，直接按前缀处理字符串
  function esc(s){ return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;'); }
  function reTest(pattern,text){ if(!pattern)return false; try{return new RegExp(pattern).test(text);}catch(e){return false;} }
  function hasRegex(rules,key,text){ return reTest(rules[key],text); }

  function classify(text,align,firstNonempty,rules,firstCentered,inFront){
    var s=(text||'').trim();
    if(!s) return null;
    if(firstNonempty && rules.title_mode==='first_nonempty') return 'title';
    if(firstCentered && rules.title_mode==='first_centered') return 'title';
    var ap=rules.attachment_prefix||'附件';
    if(s.indexOf(ap)===0) return 'attachment';
    var np=rules.note_prefix||'注：';
    if(s.indexOf(np)===0) return 'note';
    if(hasRegex(rules,'recipient_regex',s)) return 'recipient';
    if(hasRegex(rules,'abstract_regex',s)) return 'abstract';
    if(hasRegex(rules,'toc_title_regex',s)) return 'toc_title';
    if(hasRegex(rules,'caption_regex',s)) return 'caption';
    if(hasRegex(rules,'caption_fig_regex',s)) return 'caption_fig';
    if(hasRegex(rules,'ref_regex',s)) return 'ref';
    if(hasRegex(rules,'toc_regex',s)) return 'toc';
    if(hasRegex(rules,'h1_regex',s)) return 'h1';
    if(hasRegex(rules,'h2_regex',s)) return 'h2';
    if(hasRegex(rules,'h3_regex',s)) return 'h3';
    if(hasRegex(rules,'h4_regex',s)) return 'h4';
    if(inFront){
      if(hasRegex(rules,'affiliation_regex',s)) return 'affiliation';
      if(hasRegex(rules,'author_regex',s)) return 'author';
    }
    if(hasRegex(rules,'lead_label_regex',s)) return 'body_bold';
    if(rules.signature_align_right && align==='right') return 'signature';
    if(hasRegex(rules,'signature_date_regex',s)) return 'signature';
    if(rules.signature_org_regex && reTest(rules.signature_org_regex,s) && s.indexOf('：')<0) return 'signature';
    return 'body';
  }

  // 从 <w:p ...>...</w:p> 提取纯文本
  function paraText(p){
    var out='';
    var re=/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g, m;
    while((m=re.exec(p))!==null){ out+=m[1].replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&amp;/g,'&'); }
    return out;
  }
  function paraAlign(p){
    var m=/<w:jc\s+w:val="([^"]+)"/.exec(p);
    if(!m) return 'left';
    var v=m[1];
    if(v==='center')return 'center'; if(v==='right'||v==='end')return 'right'; if(v==='both'||v==='justify')return 'justify';
    return 'left';
  }
  function ensurePPr(p){
    var m=/<w:pPr>([\s\S]*?)<\/w:pPr>/.exec(p);
    if(m) return {p:p,inner:m[1],full:m[0]};
    // 在 <w:p> 开标签之后插入
    var open=/<w:p(?:\s[^>]*)?>/.exec(p);
    if(!open) return {p:p,inner:'',full:''};
    var idx=open.index+open[0].length;
    var np=p.slice(0,idx)+'<w:pPr></w:pPr>'+p.slice(idx);
    return {p:np,inner:'',full:'<w:pPr></w:pPr>'};
  }
  function cleanPPr(inner){
    return inner.replace(/<w:jc\b[^>]*\/>/g,'')
                .replace(/<w:spacing\b[^>]*\/>/g,'')
                .replace(/<w:ind\b[^>]*\/>/g,'')
                .replace(/<w:outlineLvl\b[^>]*\/>/g,'');
  }
  function buildPPr(cfg,role){
    var size=cfg.size_pt||12, chars=cfg.first_line_indent_chars||0,
        left=cfg.left_indent_chars||0, right=cfg.right_indent_chars||0,
        hang=cfg.hanging_chars||0;
    var s='';
    var jc={center:'center',right:'right',left:'left',justify:'both'}[cfg.align||'left']||'left';
    s+='<w:jc w:val="'+jc+'"/>';
    if(hang){
      s+='<w:ind w:left="'+Math.round(size*hang*20)+'" w:firstLine="-'+Math.round(size*hang*20)+'"'+(right?' w:right="'+Math.round(size*right*20)+'"':'')+'/>';
    }else{
      var attrs='';
      if(chars>0) attrs+=' w:firstLine="'+Math.round(size*chars*20)+'"';
      if(left) attrs+=' w:left="'+Math.round(size*left*20)+'"';
      if(right) attrs+=' w:right="'+Math.round(size*right*20)+'"';
      s+='<w:ind'+attrs+'/>';
    }
    var lsp=cfg.line_spacing_pt;
    var spacing='<w:spacing';
    if(lsp){ spacing+=' w:line="'+Math.round(lsp*20)+'" w:lineRule="exact"'; }
    else{ spacing+=' w:line="'+Math.round((cfg.line_spacing||1.5)*240)+'" w:lineRule="auto"'; }
    if(cfg.space_before_pt) spacing+=' w:before="'+Math.round(cfg.space_before_pt*20)+'"';
    if(cfg.space_after_pt) spacing+=' w:after="'+Math.round(cfg.space_after_pt*20)+'"';
    s+=spacing+'/>';
    return s;
  }
  function styleRuns(p,cfg){
    var font=cfg.font||'宋体', size=cfg.size_pt||12, bold=!!cfg.bold;
    var b=bold?'<w:b/>':'<w:b w:val="0"/>';
    var rpr='<w:rPr><w:rFonts w:eastAsia="'+esc(font)+'" w:ascii="'+esc(font)+'" w:hAnsi="'+esc(font)+'" w:cs="'+esc(font)+'"/>'+b+'<w:sz w:val="'+Math.round(size*2)+'"/><w:szCs w:val="'+Math.round(size*2)+'"/></w:rPr>';
    // 为每个 w:r 添加/替换 rPr；保留 w:t 内容
    p=p.replace(/<w:r(?:\s[^>]*)?>([\s\S]*?)<\/w:r>/g,function(full,inner){
      var hasT=/<w:t(?:\s[^>]*)?>/.test(inner);
      if(!hasT) return full; // 图片等对象不改
      var clean=inner.replace(/<w:rPr>[\s\S]*?<\/w:rPr>/,'');
      // rPr 必须紧跟 w:r 开标签
      var open=/<w:r(?:\s[^>]*)?>/.exec(full)[0];
      return open+rpr+clean+'</w:r>';
    });
    return p;
  }

  var ROLE_FALLBACK={
    toc3:['toc2','toc1','toc','body'], toc2:['toc1','toc','body'],
    toc1:['toc','body'], toc:['body'], toc_title:['h1','body'],
    h4:['h3','h2','h1','body'], h3:['h2','h1','body'],
    h2:['h1','body'], h1:['body'], caption_fig:['caption','body'],
    caption:['body'], abstract:['body'], affiliation:['body'], author:['body'], ref:['body']
  };
  function fallbackRole(role,roles){
    if(roles[role]) return role;
    var alts=ROLE_FALLBACK[role]||[];
    for(var i=0;i<alts.length;i++) if(roles[alts[i]]) return alts[i];
    return roles.body?'body':Object.keys(roles)[0];
  }
  function isTocEntry(s,rules){
    if(hasRegex(rules,'toc_regex',s)) return true;
    return /[.·…]{3,}\s*\d+\s*$/.test(s);
  }
  function tocLevel(s,rules){
    if(hasRegex(rules,'toc3_regex',s)) return 'toc3';
    if(hasRegex(rules,'toc2_regex',s)) return 'toc2';
    if(hasRegex(rules,'toc1_regex',s)) return 'toc1';
    return 'toc';
  }
  function isH1(s,rules){ return hasRegex(rules,'h1_regex',s) && !isTocEntry(s,rules); }

  function typesetXml(xml,tpl,opts){
    var roles=tpl.roles||{}, rules=tpl.rules||{};
    var paragraphs=xml.split(/(?=<w:p(?:\s|>))/);
    var firstNonempty=true, firstCentered=true, inFront=!!rules.front_matter_until_h1;
    var seenH1=false, counts={}, plan=[];
    // 原版行为：若全文找不到章节标题，则不做前置跳过，全文照常排版
    var hasH1=false;
    paragraphs.forEach(function(p){
      if(!/^<w:p(?:\s|>)/.test(p)) return;
      var t=paraText(p).trim();
      if(t && isH1(t,rules)) hasH1=true;
    });
    var skipMode=(!!rules.skip_before_first_heading||inFront) && hasH1;
    var leadingNo=0, slRe=rules.skip_leading_regex, slLimit=rules.skip_leading_limit||10;
    var tocMode=false, refMode=false;
    var tocTitleRe=rules.toc_title_regex, refTitleRe=rules.ref_title_regex;
    var out=paragraphs.map(function(p){
      if(!/^<w:p(?:\s|>)/.test(p)) return p;
      var text=paraText(p), align=paraAlign(p), trimmed=text.trim();
      if(!trimmed) return p;
      leadingNo++;
      // 版头/红头区原样保留
      if(slRe && leadingNo<=slLimit && reTest(slRe,trimmed)) return p;
      var heading=isH1(trimmed,rules);
      if(skipMode && !seenH1 && !heading){
        if(!(tocTitleRe && reTest(tocTitleRe,trimmed))) return p;
      }
      var role;
      if(tocTitleRe && reTest(tocTitleRe,trimmed)){
        tocMode=true; refMode=false; role='toc_title';
      }else if(tocMode && !heading){
        role=tocLevel(trimmed,rules);
      }else{
        if(heading){
          tocMode=false;
          refMode=!!(refTitleRe && reTest(refTitleRe,trimmed));
          seenH1=true;
        }
        role=classify(trimmed,align,firstNonempty,rules,firstCentered,inFront && !seenH1);
        if(refMode && role!=='h1' && role!=='toc_title') role='ref';
      }
      role=fallbackRole(role,roles);
      var cfg=roles[role];
      if(!cfg) return p;
      counts[role]=(counts[role]||0)+1;
      plan.push({role:role,font:cfg.font||'',size:cfg.size_pt||'',text:trimmed.slice(0,70)});
      firstNonempty=false; firstCentered=false;
      var pp=ensurePPr(p);
      var ppr='<w:pPr>'+buildPPr(cfg,role)+'</w:pPr>';
      var np=pp.full?p.replace(pp.full,ppr):pp.p;
      np=styleRuns(np,cfg);
      return np;
    });
    var pageCfg=tpl.page||{};
    if(pageCfg.page_width_cm){
      out=out.map(function(seg){
        return seg.replace(/<w:pgSz\b[^>]*\/>/g,function(m){
          var w=Math.round((pageCfg.page_width_cm||21)*567), h=Math.round((pageCfg.page_height_cm||29.7)*567);
          return '<w:pgSz w:w="'+w+'" w:h="'+h+'"/>';
        }).replace(/<w:pgMar\b[^>]*\/>/g,function(m){
          var t=Math.round((pageCfg.margin_top_cm||2.54)*567), b=Math.round((pageCfg.margin_bottom_cm||2.54)*567),
              l=Math.round((pageCfg.margin_left_cm||3.17)*567), r=Math.round((pageCfg.margin_right_cm||3.17)*567);
          var at='';
          if(pageCfg.header_distance_cm) at+=' w:header="'+Math.round(pageCfg.header_distance_cm*567)+'"';
          if(pageCfg.footer_distance_cm) at+=' w:footer="'+Math.round(pageCfg.footer_distance_cm*567)+'"';
          return '<w:pgMar w:top="'+t+'" w:bottom="'+b+'" w:left="'+l+'" w:right="'+r+'"'+at+'/>';
        });
      });
    }
    return {xml:out.join(''),counts:counts,plan:plan};
  }

  function stamp(){
    var d=new Date(),p=function(n){return String(n).padStart(2,'0');};
    return ''+d.getFullYear()+p(d.getMonth()+1)+p(d.getDate())+'_'+p(d.getHours())+p(d.getMinutes())+p(d.getSeconds());
  }

  async function handle(file){
    if(!file) return;
    setStatus(tr('reading')); setProg(8);
    try{
      var buf=await file.arrayBuffer();
      if(!buf.byteLength) throw new Error('ERR_EMPTY');
      var h=new Uint8Array(buf,0,Math.min(8,buf.byteLength));
      var isOle=(h[0]===0xD0&&h[1]===0xCF&&h[2]===0x11&&h[3]===0xE0);
      var isZip=(h[0]===0x50&&h[1]===0x4B);
      if(isOle) throw new Error('ERR_OLE');
      if(!isZip) throw new Error('ERR_NOTZIP');
      setStatus(tr('classifying')); setProg(22);
      var zip;
      try{ zip=await JSZip.loadAsync(buf); }
      catch(_e){ throw new Error('ERR_CORRUPT'); }
      var docFile=zip.file('word/document.xml');
      if(!docFile) throw new Error('ERR_NODOC');
      var xml=await docFile.async('string');
      setStatus(tr('styling')); setProg(48);
      var tpl=window.CFG.templates.filter(function(x){return x.key===tplSel.value;})[0];
      var res=typesetXml(xml,tpl,{});
      zip.file('word/document.xml',res.xml);
      setStatus(tr('packing')); setProg(72);
      var blob=await zip.generateAsync({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});
      setProg(100);
      var stem=file.name.replace(/\.docx$/i,'');
      var outName=stem+'_已排版_'+stamp()+'.docx';
      var url=URL.createObjectURL(blob), a=document.createElement('a');
      a.href=url; a.download=outName; document.body.appendChild(a); a.click();
      setTimeout(function(){URL.revokeObjectURL(url);document.body.removeChild(a);},1000);
      setStatus('<span class="ok">'+tr('done')+' · '+esc(outName)+'</span>');
      var btn=document.createElement('a');
      btn.className='btn btn-primary'; btn.style.cssText='display:inline-block;margin-top:10px';
      btn.href=url; btn.download=outName; btn.textContent=tr('dl')+' ↓';
      status.appendChild(btn);
      if(document.getElementById('optReport').checked){
        report.style.display='block';
        var rows=Object.keys(res.counts).map(function(k){
          return '<tr><td>'+esc(k)+'</td><td>'+res.counts[k]+'</td></tr>';
        }).join('');
        report.innerHTML='<b>'+tr('roles')+'</b><table><thead><tr><th>role</th><th>count</th></tr></thead><tbody>'+rows+'</tbody></table>';
      } else report.style.display='none';
      setTimeout(hideProg,600);
    }catch(e){
      var m=String(e.message||e||'');
      var tip=m==='ERR_EMPTY'?tr('err_empty')
        :m==='ERR_OLE'?tr('err_ole')
        :m==='ERR_NOTZIP'?tr('err_notzip')
        :m==='ERR_NODOC'?tr('err_nodoc')
        :m==='ERR_CORRUPT'?tr('err_corrupt')
        :m;
      setStatus('<span class="err">'+tr('fail')+'：'+esc(tip)+'</span>');
      hideProg();
    }
  }

  drop.addEventListener('click',function(){fileInput.click();});
  fileInput.addEventListener('change',function(){handle(fileInput.files[0]);});
  ['dragenter','dragover'].forEach(function(ev){drop.addEventListener(ev,function(e){e.preventDefault();drop.classList.add('over');});});
  ['dragleave','drop'].forEach(function(ev){drop.addEventListener(ev,function(e){e.preventDefault();drop.classList.remove('over');});});
  drop.addEventListener('drop',function(e){ if(e.dataTransfer.files.length) handle(e.dataTransfer.files[0]); });
  setStatus(tr('ready')); applyI18n();
})();
</script>
<script src="../../_assets/site.js"></script>
</body>
</html>
'''

HTML = HTML.replace('/*JSZIP_PLACEHOLDER*/', JSZIP).replace('/*CFG_PLACEHOLDER*/', CFG_JS)
OUT.write_text(HTML, encoding='utf-8')
print('OK', OUT, len(HTML), 'chars | templates', len(templates), '| jszip', len(JSZIP))
