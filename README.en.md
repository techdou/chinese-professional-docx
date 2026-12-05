# chinese-professional-docx

<!-- techdou-show:begin -->

[简体中文](README.md)

![Chinese Professional DOCX project illustration](.github/readme/techdou-show.webp)

<!-- techdou-show:end -->

Create editable Chinese or mixed Chinese–English Word documents, or audit an existing draft and save formatting repairs to a separate copy. Use a supplied university, competition, or publisher template when one is required.

## Features

- Body paragraphs default to a two-Chinese-character first-line indent (`w:firstLineChars="200"`), 12 pt SimSun for Chinese, Times New Roman for Latin text and numerals, 1.5 line spacing, A4, and 2.5 cm margins.
- Choose from four heading schemes: 一、／（一）／1., 1／1.1／1.1.1, 第1章／1.1／1.1.1, or 第一章／一、／（一）. Each uses native Word multilevel lists and supports table-of-contents updates.
- Format and audit nine core GB/T 7714–2025 reference types (J/M/C/D/R/S/EB/DS/PP). Citations support bracketed numeric superscripts, ranges such as `[1-3]`, source page locators, and an optional author–year scheme. [Bibliography contract](references/gbt7714-2025.md)
- Number figures, tables, and equations by chapter using editable Word `SEQ`, `REF`, and `PAGEREF` fields and bookmarks. Long tables support repeating headers (`repeat-header`) or explicit continuation chunks (`explicit-chunks`) that reference the original table. Figure and table lists use Word `TOC` fields. [Cross-references and long tables](references/references-and-long-tables.md)
- Audit or explicitly repair body indentation, numbering, light-gray code shading, and three-line tables. Auditing can write a report. Formatting repairs go to a new file. Review macros, tracked changes, signatures, protection, and complex objects before editing. [Repair rules](references/repair.md)

## Requirements

Use Python 3.10+ with `python-docx` and `lxml`. Optional preview backends include LibreOffice, PyMuPDF, and desktop Word on Windows. The Word backend (`--backend word`) needs `pywin32`. Optional test dependencies are `jsonschema` and `PyYAML`. Routine document operations run locally.

## Installation and quick start

Copy the complete directory containing `SKILL.md`, `scripts/`, `references/`, and `assets/` into a skill directory supported by your host. The user-level locations are `~/.agents/skills/chinese-professional-docx/` for Codex and `~/.claude/skills/chinese-professional-docx/` for Claude Code. Keep one active copy per host. See the [installation notes](references/installation.md) for project-level locations and discovery.

Run these examples from the repository root. Substitute your own filenames as needed.

```bash
# Install development dependencies and check the environment
python -m pip install -r requirements-dev.txt
python scripts/doctor.py

# Validate a brief, create a document, then audit and render it
python scripts/docx_ops.py validate-brief assets/examples/brief.json
python scripts/docx_ops.py new --brief assets/examples/brief.json --out 正式文档.docx
python scripts/docx_ops.py pipeline 正式文档.docx --render-dir qa --summary

# Audit a draft and save a separate repaired copy
python scripts/docx_ops.py audit 旧稿.docx --details --report audit.json
python scripts/docx_ops.py fix-indent 旧稿.docx --out 修复稿.docx

# Diagnose and repair heading numbering
python scripts/docx_ops.py audit-headings 旧稿.docx --scheme chinese-formal
python scripts/docx_ops.py format-headings 旧稿.docx --scheme chinese-formal --out 编号稿.docx

# Explicitly repair code shading and three-line tables
python scripts/docx_ops.py format-code 旧稿.docx --out 代码底纹稿.docx
python scripts/docx_ops.py format-tables 旧稿.docx --all --style three-line --out 表格稿.docx

# Audit structured bibliography data
python scripts/docx_ops.py audit-bibliography assets/examples/brief-gbt7714-2025.json
```

The default doctor check inspects pywin32 and Windows registry entries. Run `python scripts/doctor.py --probe-com` to test whether Word COM launches. See [CLI commands and exit codes](references/scripts.md), [quality checks](references/qa.md), and the [compatibility matrix](docs/compatibility-matrix.md).

## Repository layout

- [SKILL.md](SKILL.md) is the skill entry point. [scripts/](scripts/) contains the CLI and helpers, and [references/](references/) contains workflow rules and documentation.
- Reuse the [DOCX template](assets/templates/base.docx) or [DOTX template](assets/templates/base.dotx). See the [competition](assets/examples/competition.docx), [handout](assets/examples/handout.docx), [report](assets/examples/report.docx), and [component](assets/examples/components.docx) examples.
- The [example brief](assets/examples/brief.json), [JSON Schema](assets/schemas/brief.schema.json), [style profile](assets/style-profile.json), and [asset provenance](assets/provenance.json) are under `assets/`. See [tests/](tests/) and [evals/](evals/) for regression and routing checks.
- See the [English usage guide](references/usage.en.md) and [changelog](CHANGELOG.md) for more detail.

## Tests

```bash
python -m unittest discover -s tests -v
python scripts/docx_ops.py audit assets/templates/base.docx --summary
```

The current suite contains 35 regression tests. The template audit should report zero errors.

## Fonts

Use local, licensed copies of SimSun, SimHei, KaiTi, FangSong, Times New Roman, and other required fonts. The source package omits font binaries. On Windows with Word, [embed_fonts.py](scripts/embed_fonts.py) saves in place by default. Set `--out` to preserve the input and embed only where the applicable license allows it. The [merge helper](tools/merge_full_original.py) can combine this source with an existing local full ZIP into a new file and check the original font assets.

## Version

Version v1.7.0 uses template version 1.3. `metadata.version` tracks changes to the API or behavior, while `template-version` tracks changes to the template binaries. [Changelog](CHANGELOG.md)

## Limits and provenance

- Treat the default layout as a general starting point. Check a formal submission against the required template and review its content, citations, fields, and page breaks.
- Verify bibliographic data against its original sources. Preformatted legacy references can be retained with an unverified flag.
- Review final pages in the intended Word or WPS environment. A LibreOffice preview only reflects that renderer.
- The public source contains no open-source license. See the [source and delivery notes](references/sources.md) for standards, fonts, and document distribution.
