---
name: lab-report
description: >-
  Write, format, and review university course lab reports in Microsoft Word (.docx).
  Use this skill whenever the user asks to write or draft a lab report (chapter-by-chapter or full),
  follow a course Word template or their personal Word report style, or proofread/review a lab report
  for AI-isms, factual/data consistency, clarity, grading impact, and independent instructor-perspective feedback.
---

# 课程实验报告编写与审校流程

本 Skill 服务于 Word (`.docx`) 课程实验报告的全流程：**规范分章编写** + **两阶段审校（P0–P3 清单自查 + 独立老师视角盲审）**。

> **环境依赖**：脚本 [docx_helper.py](./scripts/docx_helper.py) 依赖 Python 3 与 `python-docx`（若缺失可通过 `pip install python-docx` 安装；Linux/macOS 下如无 `python` 命令请改用 `python3`）。

---

## 核心原则

1. **模板优先级**：
   - 如果用户提供了**课程 Word 模板**（`.docx`），严格保留并遵循该课程模板的封面、章节结构、字体、样式与页眉页脚；仅在课程模板未规定的细节（如纯白三线表、图题/表题位置、无边框浅灰代码块）参考 [format-prefs.md](./references/format-prefs.md)。
   - 如果**没有课程模板**，直接以 [reference-template.docx](./resources/reference-template.docx) 作为底板，并严格执行 [format-prefs.md](./references/format-prefs.md) 的全部规范（含独立封面、自动目录、标准 7 章结构——较简短的实验可按需合并精简章节）。
2. **审校绝不静默覆盖原稿**：审校模式下，**必须先输出完整的审校建议与老师视角盲审意见，等用户明确确认要采纳哪些修改后，再动手修改 `.docx`**。
3. **数据驱动、绝不编造**：任何数值、差值、耗时、准确率、截图结论必须来自用户提供的实验记录、代码输出或图表；缺失数据时明确提醒用户补测，严禁编造。

---

## 模式 A：编写 / 分章撰写 Word 实验报告

1. **摸清材料与模板**：
   - 收集用户提供的实验指导书、代码、运行日志、原始数据、截图及课程模板（如有）。
   - 若有课程模板，先运行检查脚本摸清它的样式、表格和章节占位结构：
     ```bash
     python "<skill_dir>/scripts/docx_helper.py" inspect "<course_template.docx>"
     ```
   - 若无课程模板，先阅读 [format-prefs.md](./references/format-prefs.md)，并使用 [docx_helper.py](./scripts/docx_helper.py) 提供的 `init` 命令和排版组件函数（`add_cover_page`, `add_toc_page`, `add_heading`, `add_subtask_heading`, `add_body`, `add_equation`, `add_three_line_table`, `add_code_block`, `add_figure`, `add_caption`）生成规范的 `.docx`。
2. **分章撰写、高标准行文**：
   - 优先按章节推进，无模板时默认采用 7 章结构（`1 实验目的` → `2 实验内容` → `3 实验原理` → `4 实验环境与实验对象` → `5 实验过程与方案设计` → `6 实验结果与分析` → `7 实验总结与思考[实验结论/实验局限/改进思路]`）。
   - 行文保持**短段精炼（2–4 句一段）、用具体数值和差值说话、诚实交代实验边界与局限**，从源头规避 [review-checklist.md](./references/review-checklist.md) 中的 AI 痕迹与空洞套话。
   - 严禁把 Markdown 标记（如 `**加粗**`、`###`、`` `code` ``）直接原样写进 Word 段落文本。
   - 表题在纯白三线表上方（开启「与下段同页」避免孤立表题）；图题在居中图片下方；正文中必须显式引用并解读每一张图和每一个表。
3. **初稿完成后主动提示**：提醒用户可以触发「审校模式」跑一遍 P0–P3 清单自查 + 老师视角独立盲审。

---

## 模式 B：全面审校 Word 实验报告（推荐两阶段流程）

当用户要求检查、审校、润色或评价实验报告时，严格按以下 4 步执行：

### 第 1 步：自动化体检 + P0–P3 清单自查

1. 运行 [docx_helper.py](./scripts/docx_helper.py) 对目标 `.docx` 做机械体检（AI 痕迹、敏感路径/密钥、图表编号连续性与引用交叉校验），并导出带段落编号的纯文本与表格快照到临时目录（避免污染用户的课程文件夹）：
   ```bash
   python "<skill_dir>/scripts/docx_helper.py" inspect "<report.docx>" --out "<temp_dir>/report_dump.md"
   ```
2. 阅读 [review-checklist.md](./references/review-checklist.md)（无课程模板时同时对照 [format-prefs.md](./references/format-prefs.md)），结合工作区中的实验指导书、代码、日志、原始数据，按 `P0`–`P3` 四个维度逐项核查（如用户时间紧，可仅查 `P0 + P1`）。

### 第 2 步：独立老师视角盲审（跨智能体自适应）

为了避免同一上下文带来的“作者盲区”，必须按 [reviewer-prompt.md](./references/reviewer-prompt.md) 执行第二轮独立盲审：

1. **支持子代理的环境（优先）**：启动一个**隔离上下文的只读子代理**扮演严厉的任课老师/助教（例如：Antigravity 中使用只读 `research` 子代理；Claude Code / Cursor / Codex 等使用各自内置的只读 Subagent / Agent / Task 机制）。
   - **隔离约束**：只传入 `<temp_dir>/report_dump.md`（及原始 `.docx` 路径）、实验要求路径（如有）和原始数据/代码路径（如有）；**禁止透传**写作对话历史或第 1 步找出的修改清单，确保子代理完全独立读稿并打分挑刺。
2. **不支持子代理的环境（降级兜底）**：在汇报中明确说明当前工具未提供独立子代理隔离，严格按照 [reviewer-prompt.md](./references/reviewer-prompt.md) 的四段式评审框架，脱离作者立场从零通读并给出客观打分与挑刺意见（可提示用户必要时另开新对话粘贴该模板复核）。

### 第 3 步：合并汇报，等待用户确认（不改文件）

将第 1 步的自查结果与第 2 步的老师视角盲审意见合并整理，按以下清晰结构呈给用户：

1. **一、问题与修改建议清单（按优先级分组，与 `review-checklist.md` 严格一一对应，带编号方便勾选）**
   - `P0（事实、数据与逻辑硬伤）`
   - `P1（AI 痕迹与语言表达）`
   - `P2（学术深度与完整度）`
   - `P3（Word 排版与交付卫生）`
   - 每条建议必须写明：**编号 + 位置（如 `[P014]` / `表 2`） + 问题说明 + 原文片段 + 建议改法**。
2. **二、独立审稿人（老师视角）盲审意见**
   - 完整提炼独立评审给出的整体评价与预估档位、最高扣分风险、以及从“良好”冲向“优秀”的 2–3 条核心提分建议。
3. **三、等待拍板**
   - 明确询问用户：采纳全部建议，还是指定采纳哪些编号（例如“全改，除了第 4 条”或“只改 P0 和 P1”），确认后再执行修改。

### 第 4 步：执行已确认的修改并输出变更日志

收到用户确认后：
1. **安全保存**：默认输出为 `<原文件名>_revised.docx`（不覆盖原文件），除非用户明确要求直接覆盖原文件。
2. **精准修改**：修改文字时尽量保留原有段落样式、字体和嵌套排版，不破坏课程模板结构；修改完成后再跑一次 `docx_helper.py inspect` 确认没有引入新问题或残留 Markdown 符号。
3. **必报修改清单**：向用户逐条汇报本次实际修改了哪些内容（对应编号、段落位置、改前 -> 改后摘要），以及因需要补测数据/补充截图而留给用户手动确认的待办项。
