# Document Data Validator (文档数据验证器)

## 项目结构

```
.
├── SKILL.md                          # Skill 定义（前注 + 执行流程 + 质量清单）
├── README.md                         # 中英双语项目说明
├── requirements.txt                  # Python 依赖（openpyxl / xlrd）
├── .gitignore
├── scripts/
│   └── read_structured_file.py       # 结构化数据文件读取辅助脚本
└── .claude/
    └── CLAUDE.md                     # 本文件（项目级文档）
```

## Skill 用途

对用户提供的文字进行文件内容核查，逐一验证其中提及的文件、条款和数字是否与实际文件完全一致。

核心原则：零编造 — 找不到就报"找不到"，绝不推测或补全。

## 辅助脚本

```bash
python scripts/read_structured_file.py <文件路径> [options]
```

参数：
- `--sheet <名称>` — Excel 工作表名
- `--search <关键词>` — 搜索关键词
- `--format text|markdown` — 输出格式（markdown 可粘贴到验证报告）
- `--max-rows <N>` — 限制最大读取行数

详细用法见 `python scripts/read_structured_file.py --help`。

## 开发注意事项

- SKILL.md 的 `allowed-tools` 列表决定该 Skill 执行时可调用的工具
- 添加新工具或新文件后，同步更新 SKILL.md
- 脚本依赖见 `requirements.txt`：`pip install -r requirements.txt`
