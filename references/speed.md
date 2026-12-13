# 批量、缓存与模板

在技能根目录用Python 3.12 运行。输入为本机可信作业，所有输出目标均须是新路径。

## 按改动选最快的有效路径

- 同一份报告再排版，给 `scripts/layout.py 原稿.docx 新作业目录 配置.json 上轮作业目录` 提供上轮路径，精确匹配时复用参考 PDF 和尺寸。旧版无 measure.json 时第一次重新编译。
- 迭代修改时追加 `--incremental`。独立公式按 TeX 表达式和测量环境匹配，未命中者去重并合并到一次 XeLaTeX 测量。完整样式、对齐组、保护和校验仍执行。行内式原本没有独立测量。看 layout.json 的 measure 和 full_pdf。delta 作业只输出新版参考源码和尺寸，不能交付旧参考 PDF。只动正文时也要检查 Word 换页情况。
- 缓存由上轮作业携带，不依赖共享数据库。工具链、宏包、字体变更或信任状态不明时省略上轮目录，重新编译。缓存核对可见的依赖、时间戳、尺寸及校验和，无法覆盖所有外部环境变化。
- 批量用 `scripts/batch.py jobs.json --workers 2`。输入是 UTF-8 JSON 数组，每项有 src、folder，可选 config、prior 和布尔 incremental。每个作业使用不同的绝对目录。默认 2，最多 4。可用内存低于 3 GiB 时最多 2 个，低于 1 GiB 时自动串行。并行处理独立报告，单一文档内不拆断章节和跨页关系。
- 多份 DOCX 合并为一条 `scripts/word_pdf.py 甲.docx 甲.pdf 乙.docx 乙.pdf --index`，复用独立的 Word 实例。只看目标式时去掉 --index，按文件顺序追加 `--formula 3.0 --formula 5.0`。需要前后页时加 `--pad 1`。完整交付逐页验收。
- 只回看已有渲染，用 `scripts/word_pdf.py 原稿.docx 片段.pdf --pages 2 3 --from-render 甲.pdf.preview.json`。页码从 1 开始。DOCX 和 PDF 指纹均需一致。动态域、链接、字体和打印环境可能变化，不用于代替交付时的实际渲染。

## 复用课程模板

首次使用时先按第 3 项从已核对的文档和配置生成模板。只复用版式、保护位置与结构指纹，另行提供当前文档的公式和实验数据。

1. 用 `scripts/profile_word.py apply 新稿.docx 模板.json 新配置.json`。检查报告的标题和题注变动提示。若结构不匹配，按新稿重新映射块号，或加 `--defaults-only` 只取通用字号、行距等。不要强套旧块号。
2. 检查代码、空白、表格、保护区及新内容的长公式。公式和特定覆盖另由当前稿提供。可用 `--overrides 本次配置.json`，要求该文件带当前稿的 source_sha256，按顶层键覆盖。模板不能恢复原任务单独指定的数学改写。
3. 验证新版后可用 `scripts/profile_word.py save 已核验原稿.docx 对应配置.json 新模板.json` 保存该布局。模板是配置，不能替代课程 Word 底稿。生成或读取时均核对真实模板要求。
