# 整篇学术 Word

## 选取输入

已有报告或教师模板以原件副本为底稿。先确认版本、须保护的页面与填空区域。指定位置的正文、数据与公式写入副本，保留未授权更改的结果。不因排版补造测试、图片或实测数据。封面、课程格式和用户修订优先。较复杂的原模板先完成内容填充再排版。

无模板的新稿可由本技能生成 A4 初稿。用 UTF-8 JSON 表达正文、表格、程序和 LaTeX 数学内容。示例见 [sample.json](sample.json)。图片块使用 role 为 image、path 为相对 JSON 文件的本地 PNG/JPEG 路径、可选 width_mm。行内公式以成对的 $ 包围，独立公式的 text 只写公式。公式内的反斜杠按 JSON 转义。不要从不可信输入透传 TeX 命令、宏包、文件引用或外部链接。对公式只使用复核过的数学记号。

## 本机运行

在技能根目录的 PowerShell 中调用，示例路径相对技能根目录，也可改用绝对路径。命令里的目录应是尚不存在的新路径。

```powershell
$py = '.\.venv\Scripts\python.exe'
& $py -B -X utf8 scripts/draft.py references/sample.json out/draft
& $py -B -X utf8 scripts/layout.py out/draft/draft.docx out/layout out/draft/layout.json
& $py -B -X utf8 scripts/word_pdf.py out/layout/typeset.docx out/preview.pdf
```

已有文档从第二条开始，先用 `scripts/inspect_doc.py 报告.docx` 查看各正文块序号和完整文件指纹。自行准备适配该份报告的配置，尤其是没有原生样式的标题、代码段、自动编号和封面。表格、插图和章节设置由 Word 底稿保留。默认版式为中文宋体、西文 Times New Roman、数学 Cambria Math，正文 12 磅、基线 20 磅。遇到模板有不同字号或版式，按模板调整配置或适配脚本后再导出，不强行覆盖。复杂文档中遇到多个分节、域、修订、嵌入对象、特殊公式、浮动图、横排跨页大表等，先确定适用范围。TeX 用最后一节的纸张和边距作为参考，表格只做近似重排，不能把参考稿直接当成提交版。

## 局部覆盖与保护

配置文件用 UTF-8 JSON。正文块号从 0 开始，包括表格，不等于 Word 段落号。正文变化后按新指纹重新核对。公式 ID 例如 32.1 表示块 32 内的第二个公式。

- source_sha256 绑定源文档。protect 为按原 XML 保留的块号数组。不要给受保护块设置替换公式。
- roles 将块号字符串映射为 title、h1、h2、h3、body、label、caption、display、image、code 或 keep。图表、代码默认保留。只在必要时指定自动编号的文字前缀 prefix，供 TeX 参照，避免 Word 重复编号。
- math 将公式 ID 映射到新 LaTeX 字符串，替换前核对题意和符号。只提供参考表达式时用 {"tex":"x_i"} 保留已有数学结构。未指定的原生公式从 OMML 读取。遇到不支持的结构时提供准确的参考式并保留已有结构。数学层级由 Office MML2OMML.XSL 转换，不把 MathML 塞进 OMML 容器。单个转换式内的显式间距命令应放在结构完整的表达式之间，嵌套分式内的空隙另行处理。
- size、leading 控制正文大小与基线。math_sizes 对指定块设置数学字号，align_groups 为相邻等式的块号分组。过长分组自动回到单行居中。compact、no_indent、hanging、keep_next、release_next、standalone 都是数字块号数组。breaks 用字符串块号，spacing 用块号字符串映射到段前、段后、最小行距的磅数数组。仅在检查发现问题时调整。activate_equations 仅用于已有实际公式但仍标为临时占位符的控件。
- 重要公式推荐先用 LaTeX 明确表达分组、上下限、函数和括号。对照原式检查负号、幂次、根号覆盖范围、矩阵条件和数字精度。用户要求保留原式时不要等价改写。MathType 或图片公式需单独处理。

## 输出及提速

试排目录保留 reference.tex、reference.pdf、layout.tsv、layout.json 及 typeset.docx。真实 XeLaTeX 编译测量版心、基线、缩进和独立公式宽高，Word 保留自己的分页及原生数学结构。不可保证与 PDF 逐像素一致。

多篇报告使用 [批量编译及模板复用](speed.md)。有已验证的上轮作业时传入其目录，内容变化的试排加 --incremental。测量模式不生成新版整篇参考 PDF，若需要最新版 TeX 参照 PDF，去掉此开关。以新稿的实际 Word 渲染作为交付依据。

检查 layout.json 的 invariants、公式清单、原稿指纹和关键读数。逐页看 Word 实际渲染，重点对照 TeX 的公式层级与相对间距。修复长式换行、孤标题、压线、图题和评价表跨页等。按受影响的块迭代。提交可编辑 Word，只有需要对照时才附 PDF。