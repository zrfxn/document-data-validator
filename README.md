# 📄 Document Data Validator / 文档数据验证器

[![Claude Code Skill](https://img.shields.io/badge/Claude%20Code-Skill-8A2BE2)](https://claude.ai/code)

A **Claude Code Skill** that automatically verifies file references, clauses, and numerical data in user-provided text against actual source files. Designed for contract review, financial data verification, policy compliance checking, and standard document auditing.

一个 **Claude Code Skill**，用于自动核验用户文字中提及的文件引用、条款内容和具体数字是否与实际文件完全一致。适用于合同核查、财务数据核验、政策条款比对、标准文件引用核实等场景。

---

## ✨ Features / 功能

| English | 中文 |
|---------|------|
| Locate files by name, path, or document number | 通过文件名、路径或编号定位文件 |
| Extract and verify clause/section references | 提取并核查条款/章节引用 |
| Cross-check numerical data (amounts, dates, percentages, etc.) | 交叉核验数值数据（金额、日期、百分比等） |
| Support multiple file formats: `.txt`, `.md`, `.pdf`, `.docx`, `.csv`, `.xlsx`, `.json` | 支持多种文件格式 |
| Structured verification reports with clear pass/fail markers | 结构化验证报告，标记清晰 |
| Cross-table data relationship verification | 跨表格数据关系验证 |

## 🚫 Zero Fabrication Principle / 零编造原则

> **Never guess, never speculate, never fabricate.**
>
> **绝不推测、绝不补全、绝不捏造。**

- File not found → report "file not found"
- Clause not found → report "clause not found"
- Data mismatch → report the actual value vs. the stated value
- 文件不存在 → 报"文件不存在"
- 条款找不到 → 报"条款未找到"
- 数据不一致 → 报告实际值 vs 声称值

---

## 🚀 Usage / 使用方式

### Trigger Phrases / 触发指令

The skill activates when you say:

该 Skill 在以下场景自动触发：

- "帮我验证这段话里的数据/条款对不对" / "Verify the data in this text"
- "这段文字引用了某个文件，帮我核对一下" / "Check this text against the referenced file"
- "验证文件内容" / "Verify file content"
- "核查文件数据" / "Audit document data"
- Or paste text containing file references (contract numbers, standard IDs, clause citations)
- 或粘贴包含文件引用的文字（合同编号、标准号、条款引用）

### Example / 示例

**Input:**

```
根据合同编号 2024-A-001 第3条，违约金为合同总额的10%，即人民币500万元。
```

**Output:**

```
## 📋 文件数据验证报告

**涉及文件**: 合同编号 2024-A-001 → 实际路径: ./contracts/2024-A-001.pdf

### 逐项核查结果

| 核查项 | 用户文字 | 文件实际内容 | 结论 |
|--------|---------|-------------|------|
| 第3条 违约金比例 | 合同总额的10% | 合同总额的8% | ❌ 数据不符 |
| 第3条 违约金金额 | 500万元 | 400万元 | ❌ 数据不符 |
```

---

## 🔧 Components / 组件

### 1. [SKILL.md](SKILL.md) — Skill Definition / Skill 定义

The main skill manifest that defines triggers, execution flow, edge case handling, and quality assurance checklist. This is the "source of truth" for the skill's behavior.

主清单文件，定义触发条件、执行流程、边界情况处理和质量保证清单。

### 2. [scripts/read_structured_file.py](scripts/read_structured_file.py) — Data Extraction Script / 数据提取脚本

A helper script for reading structured data files:

结构化数据文件读取辅助脚本：

```bash
python scripts/read_structured_file.py <filepath> [--sheet <name>] [--search <keyword>]
                                                [--format text|markdown] [--max-rows <N>]
```

**Supported formats / 支持格式**: `.csv`, `.xlsx`, `.xls`, `.json`

**Features / 特性**:
- Automatic encoding detection (UTF-8 → GBK fallback) / 自动编码检测
- Automatic CSV delimiter detection / 自动 CSV 分隔符检测
- Markdown table output for reports / Markdown 表格输出
- Large file protection / 大文件保护

### 3. [.claude/CLAUDE.md](.claude/CLAUDE.md) — Project Documentation / 项目文档

Project-level documentation for Claude Code sessions.

---

## 📋 Verification Report Format / 验证报告格式

```
## 📋 文件数据验证报告

**验证时间**: [timestamp]
**涉及文件**: [file path]

### 文件状态
- ✅ 文件已找到: `[path]`
- ❌ 文件未找到

### 逐项核查结果
| 核查项 | 用户文字 | 文件实际内容 | 结论 |
|--------|---------|-------------|------|
| ...   | ...     | ...         | ✅/❌/⚠️ |

### 总结
- ✅ 正确项: N
- ❌ 错误/不符项: N
- ⚠️ 表述有出入: N
```

---

## 🧪 Special Cases / 特殊场景处理

- **Multiple files** / 多文件: Each file is verified independently
- **Unreadable formats** / 不可读格式: Prompts user to provide readable version
- **Ambiguous clause references** / 模糊条款引用: Keyword search fallback
- **Digital format differences** / 数字格式差异: Normalizes and compares (e.g., "100万" vs "1,000,000")
- **Multiple candidates** / 多候选: Lists all and asks user to confirm
- **Cross-table relationships** / 跨表关系: Validates aggregate relationships across tables

---

## 📦 Installation / 安装

This is a Claude Code Skill. Place it in your Claude Code project directory:

```bash
git clone <repo-url> document-data-validator
cd document-data-validator
```

The skill is automatically recognized when Claude Code starts in this directory.

For structured file support, install optional Python dependencies:

```bash
pip install openpyxl    # For .xlsx files
pip install xlrd        # For .xls files (legacy)
```

---

## 🔒 Security / 安全

- The skill only reads files within the project workspace
- No data is sent to external services
- All verification is performed locally against the actual files
- 仅读取工作区内的文件
- 不向外部服务发送任何数据
- 所有验证均基于实际文件的本地内容

---

## 📄 License / 许可

MIT
