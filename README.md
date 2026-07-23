# ai-monthly-report

Cursor Agent Skill：根据本月（或指定周期）的 **Cursor / Codex / Claude** 等 AI 对话记录，在你确认要写的大标题与核心点后，生成对标工程师周报样例质量的 **工作月报 / 周报 DOCX**。

## 别人怎么用

### 1. 安装到本机 Cursor Skills

把本仓库克隆到个人 skills 目录（注意目录名保持 `ai-monthly-report`）：

```powershell
# Windows
git clone https://github.com/TJ111m/ai-monthly-report.git "$env:USERPROFILE\.cursor\skills\ai-monthly-report"
```

```bash
# macOS / Linux
git clone https://github.com/TJ111m/ai-monthly-report.git ~/.cursor/skills/ai-monthly-report
```

或手动下载 ZIP，解压到：

| 系统 | 路径 |
|------|------|
| Windows | `%USERPROFILE%\.cursor\skills\ai-monthly-report\` |
| macOS / Linux | `~/.cursor/skills/ai-monthly-report/` |

目录内需包含 `SKILL.md`（Cursor 靠它发现 Skill）。

### 2. 在 Cursor 里触发

新开 Agent 对话，例如：

- 「用 ai-monthly-report 根据本月 Cursor 聊天记录生成月报」
- 「按周报样例生成本月 AI 工作汇报」

Skill 会先 **ASK 封面姓名**（不答则默认「张三」），再采集并聚类候选主题，然后 **ASK 你勾选**：

1. 大标题（主题章）
2. 核心点（`2.1 / 2.2…`）
3. 结构配件（概述 / 命令节选 / 总结 / 截图 / 下周计划）

**未勾选的内容不会写入文档。**

### 3. 输出物

通常在当前工作区：

```
reports/
  ├─ *_月报.docx
  ├─ report_outline.json
  ├─ _ai_chats/chats_index.json
  └─ _screenshots/          # 若你勾选了运行截图
```

## 功能概览

| 步骤 | 说明 |
|------|------|
| 采集 | `scripts/collect_ai_chats.ps1` 扫描 Cursor `agent-transcripts`、Codex、Claude 等 |
| 选题 | 强制 ASK：大标题 + 核心点 + 结构配件 |
| 撰稿 | 五段式：功能 → 思路 → 命令/代码 → 困难与解决 → 成果 |
| 出稿 | `scripts/build_report.ps1`（OpenXML，无需 Word/Python）或 `build_report.py` |

质量标准见 [QUALITY_BAR.md](QUALITY_BAR.md)，结构见 [REPORT_FORMAT.md](REPORT_FORMAT.md)。  
脱敏样例周报：`assets/reference-sample.docx`（虚构内容，仅示范文风与结构）。

## 手动跑脚本（可选）

### 采集对话索引

```powershell
powershell -ExecutionPolicy Bypass -File "$env:USERPROFILE\.cursor\skills\ai-monthly-report\scripts\collect_ai_chats.ps1" `
  -StartDate 2026-07-01 -EndDate 2026-07-31 `
  -OutDir "$PWD\reports\_ai_chats"
```

### 由 outline 生成 DOCX

先按 [REPORT_FORMAT.md](REPORT_FORMAT.md) / `assets/example_outline.json` 写好 `report_outline.json`，再：

```powershell
powershell -ExecutionPolicy Bypass -File "$env:USERPROFILE\.cursor\skills\ai-monthly-report\scripts\build_report.ps1" `
  -Outline "$PWD\reports\report_outline.json" `
  -OutFile "$PWD\reports\我的月报.docx"
```

有 Python 时也可用：

```powershell
pip install python-docx
python "$env:USERPROFILE\.cursor\skills\ai-monthly-report\scripts\build_report.py" `
  --outline "$PWD\reports\report_outline.json" `
  --out "$PWD\reports\我的月报.docx"
```

## 仓库结构

```
ai-monthly-report/
├── SKILL.md                 # Cursor Skill 入口（必读）
├── REPORT_FORMAT.md         # 文档骨架与 JSON schema
├── QUALITY_BAR.md           # 文风与详述密度标准
├── README.md
├── scripts/
│   ├── collect_ai_chats.ps1 # 采集 AI 对话
│   ├── build_report.ps1     # OpenXML 生成 docx（推荐）
│   └── build_report.py      # python-docx 备选
└── assets/
    ├── reference-sample.docx
    ├── reference-sample-text.txt
    └── example_outline.json
```

## 环境要求

- **Cursor**（Agent / Skills）
- **Windows PowerShell**（采集与默认出稿脚本；macOS 用户可用 Agent 按 `SKILL.md` 流程 + Python 出稿）
- 可选：Python 3 + `python-docx`、本机已安装的 Codex / Claude 会话目录

## 隐私说明

- 对话采集默认只读本机 Cursor / Codex / Claude 本地文件，**不会自动上传聊天内容到本仓库**。
- 生成报告前请自行检查 outline / docx，避免把密码、内网地址、未公开业务细节写进要外发的文档。
- `assets/reference-sample.*` 已脱敏为虚构示例；请勿把真实周报原文提交回本仓库。

## License

MIT
