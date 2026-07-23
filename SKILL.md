---
name: ai-monthly-report
description: >-
  Collects this month's AI chat transcripts from Cursor, Codex, Claude Code and
  similar tools, asks the user which major titles and core points to include,
  then generates a high-quality Chinese weekly/monthly work report DOCX matching
  the anonymized sample format. Must ASK for author name (fallback 张三) and
  section selection before drafting. Use when the user asks for 周报, 月报,
  AI工作汇报, 根据聊天记录生成报告, Cursor/Codex 对话汇总, or sample weekly-report style.
---

# AI 月报 / 周报生成

根据本月（或指定周期）的 AI 对话记录，自动归并 Cursor / Codex 等来源，按样例周报质量标准生成 `.docx`。

## When to use

- 用户要写/生成周报、月报、工作汇报
- 用户提到根据 Cursor / Codex / Claude / AI 聊天记录出文档
- 用户要求对标 `assets/reference-sample.docx` 的详细排障文风

## Non-negotiable quality bar

生成质量必须对标样例，而不是摘要流水账。详细标准见 [QUALITY_BAR.md](QUALITY_BAR.md)，结构见 [REPORT_FORMAT.md](REPORT_FORMAT.md)。

每个详述小节必须包含：

1. **要实现的功能** — 目标与成功标准
2. **思路与实现** — 技术方案与落地步骤
3. **关键命令/代码** — 可复现的命令或代码节选（真实，勿编造）
4. **遇到的困难与解决** — 现象 → 根因 → 对策 → 验证（写细）
5. **成果** — 可验证结果

禁止：空泛“完成了某某”；禁止只有结论没有排障链；禁止编造未出现在对话/仓库中的命令与代码。

## Hard gate: ASK before writing

**起草正文 / 生成 DOCX 之前，必须先让用户勾选大标题、核心点与结构配件，并等到明确确认。**

未确认不得写满篇；用户未勾选的候选不得写入文档。详见下方 **Step 3.5**。

## Workflow checklist

复制并跟踪：

```
任务进度:
- [ ] 1. 确认周期、作者、输出路径
- [ ] 2. 采集 AI 对话索引
- [ ] 3. 阅读高价值对话并聚类候选主题/核心点
- [ ] 3.5 ASK 用户勾选大标题 + 核心点 + 结构配件（未确认则停止）
- [ ] 4. 仅对已确认部分核对证据
- [ ] 5. 起草结构化 JSON 大纲
- [ ] 6. 若用户要截图：采集运行截图
- [ ] 7. 生成 DOCX
- [ ] 8. 对照样例自检
```

### Step 1 — Confirm inputs

向用户确认（缺省可推断）：

| 参数 | 默认 |
|------|------|
| `period` | 本月（也可本周 / 自定义起止） |
| `author` | **必须 ASK**；用户不答或跳过时用 `张三` |
| `title` | 工作月报 / 工作周报 |
| `output` | 当前工作区 `reports/` 下 |
| `sources` | cursor + codex + claude（存在则采） |

**姓名规则（强制）：**

- 不要使用任何内置真实姓名作默认（含样例作者）
- Step 1 必须询问：「报告封面姓名写谁？」
- 用户明确给出姓名 → 用该姓名
- 用户不答 / 说随便 / 跳过 → 写 `张三`
- 仅当用户在同一条消息里已经写明姓名时，可跳过追问

此步**不替代** Step 3.5 选题确认。

### Step 2 — Collect chat index

运行采集脚本（Windows）：

```powershell
powershell -ExecutionPolicy Bypass -File "$env:USERPROFILE\.cursor\skills\ai-monthly-report\scripts\collect_ai_chats.ps1" `
  -StartDate 2026-07-01 -EndDate 2026-07-31 `
  -OutDir "$PWD\reports\_ai_chats"
```

脚本会扫描并写出 `chats_index.json`，来源包括：

- **Cursor**：`~/.cursor/projects/*/agent-transcripts/**/*.jsonl`
- **Codex**：`~/.codex/sessions/**`、`~/.codex/history*`（若存在）
- **Claude Code**：`~/.claude/**/conversations*`、项目内 `.claude` 会话（若存在）
- **Open WebUI / 其他**：用户显式提供的导出目录（`-ExtraDir`）

然后阅读索引，按 `score` 与主题挑选高价值会话深入读原文（不要只读标题）。

### Step 3 — Cluster into candidate themes（仅候选）

把对话归并为 **候选** 大标题与核心点（通常 2–4 个主题候选）：

- 同一项目 / 同一故障链路 / 同一交付物 → 同一主题
- 闲聊、纯问答、与工程无关 → 标为「建议丢弃」，仍可展示给用户决定
- 每个主题下拆候选 **问题导向** 小节：`定位并解决 …`、`完成 … 闭环`

**此步只产出候选清单，不写正文。** 立刻进入 Step 3.5 ASK。

### Step 3.5 — 选题确认（强制，未确认则停止）

向用户发出「选题确认」（优先 AskQuestion；否则用编号清单让用户勾选）。三层缺一不可：

1. **大标题（主题章）** — 如「本地知识服务联调」「示例数据解析与成图」
2. **核心点（详述小节）** — `2.1 / 2.2…`；标明建议保留 / 可选 / 建议丢弃
3. **结构配件** — 工作概述、关键命令节选、章末总结、运行截图、下周计划

推荐提问形态：

```
本周期从 AI 对话里识别到这些候选内容，请勾选要写入报告的部分：

【大标题 / 主题】
□ A. …
□ B. …
□ C. …（建议丢弃：偏闲聊/无工程交付）

【核心点】（仅对已选大标题展开）
A 主题下：
  □ A1. 定位并解决 …
  □ A2. 完成 … 闭环
  □ A3. …（可选，证据较弱）
B 主题下：
  □ B1. …

【结构配件】
□ 1 工作概述
□ 各章「关键配置与命令节选」
□ 各章「总结/小结」
□ 运行截图
□ 下周计划 / 风险点

也可直接回复：只要 A+A1+A2，不要截图与下周计划。
```

规则：

- 先给 **推荐默认勾选**（高价值、证据足），再列可选与建议丢弃，并各附一行理由
- 用户可改标题、合并/拆分、增补未扫到的工作
- **仅确认后的集合**进入 Step 4+；未选内容最多一句「已排除 N 项」
- 用户说「按你推荐的来」才可按推荐默认继续
- 中途发现新主题须再次 ASK，不得擅自追加

### Step 4 — Evidence pass（仅已确认项）

只对用户勾选的大标题/核心点，从对话与本地仓库提取：

- 真实命令、配置片段、关键函数/类名
- 报错原文关键词（如 `exit code 137`、`404 page not found`）
- 可截图的运行态——且仅当用户要截图时

缺证据时：去对应项目目录核对；仍无则写「对话未完整保留该命令，以下为根据结果复现的等价验证」——**不可假装亲历不存在的细节**。

### Step 5 — Draft structured outline JSON

按 [REPORT_FORMAT.md](REPORT_FORMAT.md) 写出 `report_outline.json`，**themes/sections 必须与用户确认清单一致**。  
`困难与解决` 段落应接近样例密度（根因、资源数字、对比实验、验证命令都要有）。

### Step 6 — Runtime screenshots

仅当用户勾选「运行截图」时执行。每个已选主题至少 1 张**系统运行截图**（优先：服务 UI、健康检查终端、生成 SVG/页面、配置页成功态）。

采集方式（按可用程度选）：

1. 浏览器 MCP 打开本地服务并 `browser_take_screenshot`
2. 工程已有产物截图 / 用户提供图片
3. 终端输出截图（保存到 `reports/_screenshots/`）

在正文用「效果如图所示」等语句引出，并将图片路径写入 outline 的 `images`。

### Step 7 — Build DOCX

默认用 OpenXML 脚本（无需 Word / Python）：

```powershell
powershell -ExecutionPolicy Bypass -File "$env:USERPROFILE\.cursor\skills\ai-monthly-report\scripts\build_report.ps1" `
  -Outline "$PWD\reports\report_outline.json" `
  -OutFile "$PWD\reports\张三-2026.7-月报.docx"
```

若已安装 Python，也可用 `python-docx` 版本（排版略更细）：

```powershell
pip install python-docx
python "$env:USERPROFILE\.cursor\skills\ai-monthly-report\scripts\build_report.py" `
  --outline "$PWD\reports\report_outline.json" `
  --out "$PWD\reports\张三-2026.7-月报.docx"
```

### Step 8 — Self-check against sample

打开 [QUALITY_BAR.md](QUALITY_BAR.md) 逐项勾选。不达标则改 outline 后重新生成，不要凑合交付。

对照文本：`assets/reference-sample-text.txt`  
对照原件：`assets/reference-sample.docx`

交付前再核对：docx 目录与用户确认的大标题/核心点一致，无擅自增删。

## Matching rules (Cursor / Codex)

| 来源 | 匹配信号 |
|------|----------|
| Cursor | `agent-transcripts/**/*.jsonl`；用文件时间与消息内 timestamp 过滤周期；项目名从 `projects/<slug>` 推断 |
| Codex | `~/.codex` 下 session/history；按 mtime/JSON 时间戳过滤 |
| 主题匹配 | 用户目标句 + 反复出现的错误/组件名 + 最终 diff/命令成功 |
| 去重 | 同一故障链多会话合并为一个详述小节；子代理 transcript 并入父会话 |

## Output contract

交付物：

1. `reports/*月报*.docx`（或用户指定路径）
2. `reports/report_outline.json`（可复跑）
3. `reports/_ai_chats/chats_index.json`
4. `reports/_screenshots/*`（若有）

回复用户时给出：docx 路径、覆盖主题列表、截图数量、未纳入的低价值会话数（一句即可）。

## Additional resources

- [REPORT_FORMAT.md](REPORT_FORMAT.md) — 文档骨架与 JSON schema
- [QUALITY_BAR.md](QUALITY_BAR.md) — 文风与详述密度标准
- [assets/reference-sample-text.txt](assets/reference-sample-text.txt) — 样例纯文本
