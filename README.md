# LaTeX Word Typesetting

一个在 Windows 上编写中文学术 Word 文档的 Codex Skill。用 XeLaTeX 测量独立公式和版面，在 DOCX 中保留可编辑的 Word 原生公式（OMML），通过 Microsoft Word 核对分页。

| 任务 | 处理方法 |
| --- | --- |
| 新写报告、按已有底稿排版 | 从结构化内容或 DOCX 生成 TeX 参照稿，测量尺寸并排版 |
| 修改标题、目录或单个公式 | 只处理目标对象，独立公式按需重测 |
| 多份报告、反复试排 | 并行编译、按公式复用测量值、保存版式配置 |
| 检查改动 | 导出目标页和邻页，交付前检查完整 Word 渲染 |

## 准备环境

- Windows、Python 3.12 和桌面版 Microsoft Word。公式转换使用 Office 自带的 `MML2OMML.XSL`，非标准安装位置可用环境变量 `MML2OMML_XSL` 指向该文件。
- 安装含 XeLaTeX、ctex、fontspec、amsmath、amssymb、geometry、graphicx 和 booktabs 的 TeX 发行版。将 `xelatex` 加入 PATH，或把环境变量 `XELATEX_EXE` 设为它的完整路径。
- 参考版式使用 Windows 中文字体、Times New Roman、Cambria Math 和 Consolas。

在仓库根目录用 PowerShell 创建独立环境。示例中的输出路径应当尚未存在。

```powershell
py -3.12 -m venv .venv
$py = '.\.venv\Scripts\python.exe'
& $py -m pip install -r requirements.txt
& $py -X utf8 scripts/draft.py references/sample.json out/draft
& $py -X utf8 scripts/layout.py out/draft/draft.docx out/layout out/draft/layout.json
& $py -X utf8 scripts/word_pdf.py out/layout/typeset.docx out/preview.pdf
```

打开 `out/layout/typeset.docx` 查看可编辑文档，打开 `out/preview.pdf` 核对 Word 分页。`out/layout/reference.pdf` 是 XeLaTeX 参照稿。再次试排请选择新的输出路径。

## 在 Codex 中使用

将本仓库作为 `latex-word-typesetting` 目录放到 Codex 可发现的 skills 目录，安装依赖后在新会话中调用。也可直接运行脚本。

> 请用 $latex-word-typesetting 根据材料写一份可编辑的 Word 报告，保留模板中需要留空的地方，检查公式和分页。

- [Skill 入口](SKILL.md)
- [整篇文档与参数](references/full.md)
- [局部公式编辑](references/formula.md)
- [缓存、批量编译、预览与模板](references/speed.md)

## 使用边界与隐私

本项目处理受信任的本地输入。运行前审查公式、配置和文件引用。不要将未知 TeX 命令、脚本、外部链接或来源不明的 Office 文档交给自动化流程。使用新的输出路径，保留原稿。

文档、日志、预览、作业缓存和导出的配置可能包含正文、文件路径和文档指纹。建议把实际项目放在仓库外，仅使用合成样例测试。仓库不提供用户模板、Office 组件或字体文件。

Word 和 TeX 的分页会有差异。多分节、复杂域、MathType 对象、特殊宏和跨页表格需要额外核对。原生 Word 公式与 MathType 对象属于不同格式。
