# 课程实验报告助手 (`report-helper`)

面向高校 Word (`.docx`) 课程实验报告的跨智能体 **Agent Skill**，兼容 **Antigravity、Claude Code、Cursor、Codex、Gemini CLI** 等遵循 [Agent Skills](https://agentskills.io) 开放标准的 AI 编程与写作智能体。

## 核心能力

- **双轨 Word 排版编写**：
  - 提供课程 `.docx` 模板时：自动解析并严格遵循课程模板结构与样式；
  - 无模板时：直接套用内置的 7 章学术参考模板（独立封面、自动目录、正文独立页码、纯白三线表、无边框浅灰代码块、1.5 倍舒展行距）。
- **两阶段高质量审校（先给建议，确认后再改）**：
  1. **自动化体检 + P0–P3 四维度自查**：脚本自动检测 AI 套话残留、图表编号跳号/重号/幽灵引用/孤立图表、本机路径与密钥泄露，再结合清单核对数据算术、代码同步与逻辑严谨性；
  2. **独立老师视角盲审**：在支持子代理的环境中自动启用只读、隔离上下文的子代理，脱离作者盲区给出客观评分档位、扣分风险与提分建议（不支持子代理的环境自动降级）。
- **安全改稿**：审校默认不覆盖原稿，待你勾选确认采纳的条目后另存为 `*_revised.docx` 并输出完整修改日志。

---

## 安装方式

### 方式一：一键 CLI 安装（推荐，跨智能体）

使用通用 Agent Skills CLI 从 GitHub 直接安装：

```bash
# 安装到当前项目（交互选择目标智能体）
npx skills add QuadFlameYu/report-helper

# 安装到全局（所有项目可用）
npx skills add QuadFlameYu/report-helper -g

# 也可指定特定智能体，例如 Claude Code
npx skills add QuadFlameYu/report-helper --agent claude-code
```

随后安装 Python 脚本依赖（用于 `.docx` 生成与自动体检）：

```bash
pip install python-docx
# 或在克隆仓库根目录执行：pip install -r requirements.txt
```

### 方式二：手动克隆 / 复制安装（无需 Node.js）

```bash
git clone https://github.com/QuadFlameYu/report-helper.git
cd report-helper
pip install -r requirements.txt
```

根据你使用的智能体，将 `skills/lab-report`（或 Antigravity 整个插件目录）复制到对应位置：

| 智能体 | 全局目录（所有项目生效） | 项目级目录（仅当前项目生效） |
| :--- | :--- | :--- |
| **Antigravity** | `~/.gemini/config/plugins/report-helper`（完整插件）<br>或 `~/.gemini/config/skills/lab-report` | `.agents/skills/lab-report` |
| **Claude Code** | `~/.claude/skills/lab-report` | `.claude/skills/lab-report` |
| **Cursor** | `~/.cursor/skills/lab-report` | `.cursor/skills/lab-report` 或 `.agents/skills/lab-report` |
| **Codex / Gemini CLI** | `~/.agents/skills/lab-report` | `.agents/skills/lab-report` |

---

## 日常使用示例

安装完成后，在实验目录中直接用自然语言触发即可：

- **分章写报告（无模板）**：`按默认实验报告规范，先帮我写第 1–3 章，实验代码和数据在当前目录。`
- **套课程模板写报告**：`请参考 template.docx 的格式帮我整理这份实验报告。`
- **完整审校（P0–P3 + 老师盲审）**：`帮我从头到尾检查一下 report.docx，先出修改建议和老师视角盲审意见，确认后再改。`
- **时间紧快速审校**：`帮我只查 report.docx 的 P0 和 P1 问题，先给清单。`

你也可以直接单独运行体检脚本查看任意 Word 报告的结构与告警：

```bash
python skills/lab-report/scripts/docx_helper.py inspect path/to/report.docx
```

---

## 个性化定制

- **调整默认 Word 样式**：直接用 Word 打开 `skills/lab-report/resources/reference-template.docx` 修改封面、字体、字号或页边距并保存；如有语义规范调整，同步更新 `skills/lab-report/references/format-prefs.md`。
- **扩充审校清单**：随时编辑 `skills/lab-report/references/review-checklist.md`，追加你讨厌的 AI 套话或专业高频扣分点。

---

## 目录结构

```text
report-helper/
├── plugin.json                                     # Antigravity 插件清单
├── requirements.txt                                # Python 依赖（python-docx）
├── LICENSE                                         # MIT 协议
├── README.md                                       # 说明与安装文档
└── skills/
    └── lab-report/
        ├── SKILL.md                                # 主流程手册（分章写作 + 两阶段审校）
        ├── resources/
        │   └── reference-template.docx             # 默认 7 章学术 Word 参考报告模板
        ├── references/
        │   ├── format-prefs.md                     # Word 排版与结构规范
        │   ├── review-checklist.md                 # P0–P3 四维度审校清单与 AI 痕迹对照表
        │   └── reviewer-prompt.md                  # 独立老师视角盲审指令模板
        └── scripts/
            └── docx_helper.py                      # .docx 体检、AI/隐私扫描、编号审计与生成工具
```

## License

[MIT](./LICENSE)
