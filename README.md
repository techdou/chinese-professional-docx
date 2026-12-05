# chinese-professional-docx

<!-- techdou-show:begin -->

[English](README.en.md)

![Chinese Professional DOCX 项目配图](.github/readme/techdou-show.webp)

<!-- techdou-show:end -->

为中文及中英混排 Word 文档统一正文、标题、表格和引用格式。可从模板新建可编辑的 DOCX/DOTX，也可先审计旧稿，再将授权修复另存为副本。学校、赛事或出版方指定的模板优先。

## 功能特性

- 正文首行缩进 2 个中文字符（`w:firstLineChars="200"`），默认宋体 12 pt、英文和数字使用 Times New Roman、1.5 倍行距、A4 页面及 2.5 cm 页边距。
- 四套标题范式均使用 Word 原生多级列表。可选“一、／（一）／1.”、“1／1.1／1.1.1”、“第1章／1.1／1.1.1”或“第一章／一、／（一）”，并支持刷新目录。
- 按 GB/T 7714—2025 处理 J/M/C/D/R/S/EB/DS/PP 九类核心结构化著录。支持 `[[CITE:id]]` 方括号上标、连续区间 `[1-3]`、引文页码与可选著者—出版年制。[参考文献数据契约](references/gbt7714-2025.md)
- 图、表、公式可独立按章编号，使用 Word 原生 `SEQ`、`REF`、`PAGEREF` 域和书签。长表可用 `repeat-header` 重复表头，或用 `explicit-chunks` 显式分段并引用原表编号。插图及附表目录使用 `TOC` 域。[交叉引用与长表](references/references-and-long-tables.md)
- 可检查或局部修复正文缩进、标题编号、浅灰代码底纹和三线表。只读审计允许写出报告，排版修复需要新的输出路径。宏、修订、签名、保护与复杂对象须先审阅。[修复规则](references/repair.md)

## 环境要求

需要 Python 3.10+、`python-docx` 和 `lxml`。预览可使用 LibreOffice、PyMuPDF 或 Windows 上的桌面 Word。Word 后端（`--backend word`）还需要 `pywin32`。可选测试依赖为 `jsonschema` 和 `PyYAML`。常规文档操作可离线运行。

## 安装与快速开始

把包含 `SKILL.md`、`scripts/`、`references/` 和 `assets/` 的完整目录放到宿主支持的位置。例如 Codex 用户级目录为 `~/.agents/skills/chinese-professional-docx/`，Claude Code 为 `~/.claude/skills/chinese-professional-docx/`。每个宿主保留一个有效副本。项目级路径及宿主发现见 [安装说明](references/installation.md)。

<a id="快速开始"></a>

在仓库根目录运行以下命令。示例输出文件名可按任务替换。

```bash
# 安装开发依赖并检查环境
python -m pip install -r requirements-dev.txt
python scripts/doctor.py

# 从 brief 新建文档，审计并渲染
python scripts/docx_ops.py validate-brief assets/examples/brief.json
python scripts/docx_ops.py new --brief assets/examples/brief.json --out 正式文档.docx
python scripts/docx_ops.py pipeline 正式文档.docx --render-dir qa --summary

# 审计旧稿，再另存修复副本
python scripts/docx_ops.py audit 旧稿.docx --details --report audit.json
python scripts/docx_ops.py fix-indent 旧稿.docx --out 修复稿.docx

# 诊断与修复标题编号
python scripts/docx_ops.py audit-headings 旧稿.docx --scheme chinese-formal
python scripts/docx_ops.py format-headings 旧稿.docx --scheme chinese-formal --out 编号稿.docx

# 显式修复代码底纹和三线表
python scripts/docx_ops.py format-code 旧稿.docx --out 代码底纹稿.docx
python scripts/docx_ops.py format-tables 旧稿.docx --all --style three-line --out 表格稿.docx

# 核对结构化参考文献
python scripts/docx_ops.py audit-bibliography assets/examples/brief-gbt7714-2025.json
```

`doctor.py` 默认检查 pywin32 和注册表中的 Word 信息，显式运行 `python scripts/doctor.py --probe-com` 才会探测 Word COM 启动。完整命令与退出码见 [CLI 说明](references/scripts.md)。逐页检查、审计警告与宿主差异见 [验收规则](references/qa.md) 和 [兼容性矩阵](docs/compatibility-matrix.md)。

## 目录结构

- [SKILL.md](SKILL.md) 为技能入口。[scripts/](scripts/) 包含主 CLI、审计和渲染脚本，[references/](references/) 提供约束和用法。
- [DOCX 母版](assets/templates/base.docx) 和 [DOTX 母版](assets/templates/base.dotx) 可复用。[竞赛](assets/examples/competition.docx)、[讲义](assets/examples/handout.docx)、[报告](assets/examples/report.docx) 和 [组件](assets/examples/components.docx) 可用于查阅版式。
- [brief 示例](assets/examples/brief.json)、[JSON Schema](assets/schemas/brief.schema.json)、[样式参数](assets/style-profile.json) 和 [资产来源](assets/provenance.json) 位于 `assets/`。 [tests/](tests/) 和 [evals/](evals/) 分别包含回归测试和触发评测。
- [英文使用说明](references/usage.en.md) 与 [变更记录](CHANGELOG.md) 提供进一步参考。

## 测试

```bash
python -m unittest discover -s tests -v
python scripts/docx_ops.py audit assets/templates/base.docx --summary
```

当前测试集包含 35 项回归用例。母版自检的预期结果是 0 个错误。

## 字体说明

源码包不分发字体二进制。用有授权的本机宋体、黑体、楷体、仿宋和 Times New Roman 等字体进行预览。需要嵌入时，在 Windows Word 下使用 [embed_fonts.py](scripts/embed_fonts.py)，并注意脚本默认就地保存。需要保留原件时用 `--out` 指定新路径，字体许可须允许相应用途。[完整包合并工具](tools/merge_full_original.py) 可将本源码与已有本地完整版 ZIP 合并到新文件，并核对原包字体。

## 版本

当前版本为 v1.7.0，`template-version` 为 1.3。`metadata.version` 随 API 或行为更新，`template-version` 随母版二进制更新。[变更记录](CHANGELOG.md)

## 边界声明

- 通用默认版式只作起点。正式提交时逐项核对指定模板，确认内容、引用、交叉引用域和分页结果。
- 参考文献元数据须回到真实来源核验。旧稿预排参考文献可保留，并标记为未核验。
- 正式验收应在实际使用的 Word 或 WPS 中逐页检查。LibreOffice 的渲染结果仅对应其自身。
- 公开源码未附开源许可证。规范来源、字体和文档交付边界见 [来源说明](references/sources.md)。
