# Word 文档自动排版 · 在线工具

在线地址：https://zhangnaozi119.github.io/software/word-typeset/

浏览器端直接完成 `.docx` 排版：字体、字号、加粗、对齐、缩进、行距、页边距。文件只在浏览器里处理，不上传服务器。内置 8 套模板：通用通知、政务通知、公文、工作报告、学术论文、中科院学位论文通用 / 硕士 / 博士。

## 源码结构

| 文件 | 说明 |
| --- | --- |
| `build_typeset_web.py` | 单文件 HTML 生成器：把 JSZip 与模板配置内嵌进 `index.html` |
| `jszip.min.js` | JSZip 3.10.1，用于浏览器端读写 `.docx` 包 |
| `typeset_config.json` | 8 套排版模板配置（`roles` / `rules` / `page`） |
| `typeset.py` | 原版 Python 排版引擎（本地工作台核心逻辑） |
| `app.py` | Flask 本地 Web 工作台后端 |
| `index.html` | 本地工作台前端页面 |
| `test_typeset.js` | 在线版核心函数 `typesetXml` 的功能测试 |
| `overview.md` | 工具总览 |

在线版是 `typeset.py` 的浏览器端移植：解析 `word/document.xml` → 段落角色判定 → 写入 `w:rPr` / `w:pPr` → 重新打包下载。补齐了原版的前置内容跳过、目录项识别与分级、参考文献段落、角色回退链。

## 本地运行完整版

完整版额外支持 `.doc→.docx` 转换（本机 WPS/Word COM）、页码与目录域、每章另起右页、文件夹监视模式。

Windows：安装 Python 3.10+（勾选 Add Python to PATH），双击 `启动工具.bat`，浏览器打开 `http://127.0.0.1:8080`。首次运行自动安装 `python-docx`、`flask`、`pywin32`。

## 测试

```bash
python build_typeset_web.py
node test_typeset.js
```

`test_typeset.js` 会直接调用生成页内嵌的 `typesetXml`，对 8 套模板逐一验证。
