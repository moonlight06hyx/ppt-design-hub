# ppt-design-hub

**皮肤无关、硬门禁驱动的演示文稿总控技能与 PPT 技能组路由器（Agent Skill）**

由 **YanChunqiu** 发起并开源，用 **「单总控路由 + 互斥主引擎 + 确定性代码质检 + 真实渲染看图闭环」** 解决 AI 生成 PPT/PDF 时常见的字号缩水、Windows 中文字体乱码/豆腐块、演讲者备注泛滥、首尾深浅割裂、多技能冲突以及标题设问/AI 味重等问题。

兼容支持 Agent Skills 标准的客户端：Google Antigravity、Gemini CLI、Claude Code、Codex CLI、Cursor 等。

---

## 核心特性

- **单总控 + 互斥主引擎路由**：每次任务严格只选 1 个主引擎执行（`ppt-master` / 内置 `python-pptx` / `yu-apple`），避免多个 PPT 技能平级冲突；按需横向联动 `diagram-design` 出图与 `humanizer-zh` / `stop-slop` / `anti-defensive-writing` 去 AI 味。
- **确定性机器硬门禁 (`scripts/lint_deck.py`)**：
  - **P0 阻塞级拦截**：演讲者备注（默认禁用，`--allow-notes` 例外）、Windows 不兼容 Linux CJK 字体（含 `<a:latin>` / `<a:ea>` / `<a:cs>` 与段落 `<a:defRPr>`）、Unicode 上下标豆腐块（`U+2070–U+209F`）、字号低于下限（PPTX 正文 `< 13.5 pt` / 表格 `< 12 pt`；HTML `1920x1080` `< 24 px` / `1280x720` `< 18 px`）、文本碰撞与纵向溢出、窄徽章异常换行、低对比度、页码总数不匹配、默认阴影、原始公式下划线、15 条中英文占位符正则与越界元素。
  - **P1 质量提醒**：灰调 AI 正文（含 `#64748B`，按形状自身填充背景判断）、首尾深浅割裂、` · ` 装饰点刷屏、表格手动换行多余缩进、标题纵坐标漂移、混用项目符号、**设问钩子标题 (`QUESTION_TITLE`)**、**AI 模板腔与翻译腔 (`AI_PROSE_PATTERN`)**、**堆叠防御性免责声明 (`DEFENSIVE_HEDGING`)**。
- **内置 `python-pptx` 语义排版辅助 (`scripts/pptx_helpers.py`)**：角色化字号锁定、OOXML 原生上下标（`add_rich_runs("Li_{6}PS_{5}Cl")`）、符合 ECMA-376 顺序的三线学术表（`style_academic_table`）、`matplotlib` 主题对齐与高 DPI 透明公式渲染（`render_formula_png`）。
- **跨平台预览与接触表渲染 (`scripts/render_preview.py`)**：支持 LibreOffice (`soffice`)，并在 Windows 本机提供 **PowerPoint COM (`pywin32`)** 无缝兜底 + `pymupdf` 转逐页 PNG 与总览接触表；Stage 2 看图返修上限 **2 轮**，超限则先交付可用成品并附根因诊断卡。
- **用户指令最高优先级**：用户明确指定的模板、品牌色、字号或备注要求始终高于默认硬门禁。

---

## 技能组架构

```mermaid
flowchart TD
    U["用户 PPT / 答辩 / 汇报需求"] --> H["ppt-design-hub\n总控路由 + deck_plan 规划 + 去 AI 味检查"]
    H --> E1["主引擎 1：ppt-master\n复杂原生 PPTX / 模板 round-trip"]
    H --> E2["主引擎 2：内置 python-pptx\n快速学术直出 / 无重型环境"]
    H --> E3["主引擎 3：yu-apple\nApple 极简 4K PNG / PDF 阅读稿"]
    H -.按需横向辅助.-> A1["diagram-design\n架构图 / 流程图 / SVG"]
    H -.按需文案润色.-> A2["humanizer-zh / stop-slop\nanti-defensive-writing"]
    E1 --> QA["Gate 1: lint_deck.py\nGate 2: render_preview.py (≤2 轮)"]
    E2 --> QA
    E3 --> QA
```

---

## 快速安装

### 1. 安装 `ppt-design-hub`

```bash
git clone --depth 1 https://github.com/moonlight06hyx/ppt-design-hub.git
# 将仓库复制或联接到你的 Agent Skills 目录，例如：
#   Antigravity / Gemini CLI: ~/.gemini/config/skills/ppt-design-hub
#   Claude Code:              ~/.claude/skills/ppt-design-hub
#   Codex CLI:                ~/.codex/skills/ppt-design-hub
```

### 2. 安装 Python 依赖

```bash
pip install -r requirements.txt
# Windows 如需使用本机 PowerPoint COM 直接导出 PDF，额外安装：
pip install pywin32
```

### 3. 关联技能引导（供用户与其他 Agent 自助部署）

本仓库**不包含**任何第三方技能源码，仅通过名称松耦合路由协作。其他 Agent 在读取本技能时，如发现缺少所需关联技能，可参考 **[`references/companion-setup.md`](references/companion-setup.md)** 在征得用户确认后前往对应官方仓库自行部署：

| 关联技能 | 用途 | 官方仓库 | 协议 |
| --- | --- | --- | --- |
| `ppt-master` | 复杂原生 `.pptx` / 重型模板 round-trip | [`hugohe3/ppt-master`](https://github.com/hugohe3/ppt-master) | MIT |
| `yu-apple` | `1920x1080` Apple 风 4K PNG / PDF 阅读稿 | [`ttyineworld/yu-apple`](https://github.com/ttyineworld/yu-apple) | MIT |
| `diagram-design` | 54 类杂志级 HTML/SVG/PNG 示意图 | [`cathrynlavery/diagram-design`](https://github.com/cathrynlavery/diagram-design) | MIT |
| `Humanizer-zh` | 中文去 AI 味润色 | [`op7418/Humanizer-zh`](https://github.com/op7418/Humanizer-zh) | MIT |
| `stop-slop` | 英文去 AI 味润色 | [`hardikpandya/stop-slop`](https://github.com/hardikpandya/stop-slop) | MIT |
| `anti-defensive-writing-Skill` | 学术叙事去防御性叠甲 | [`Adkid-Zephyr/anti-defensive-writing-Skill`](https://github.com/Adkid-Zephyr/anti-defensive-writing-Skill) | MIT |

---

## 脚本独立使用

```bash
# 机器质检（默认禁止演讲者备注；如需保留请附加 --allow-notes）
python scripts/lint_deck.py path/to/deck.pptx
python scripts/lint_deck.py path/to/deck.html

# 导出逐页 PNG 与总览接触表
python scripts/render_preview.py path/to/deck.pptx --out preview/ --dpi 150
```

---

## 目录结构

```text
ppt-design-hub/
├── SKILL.md                          # 技能主入口与总控路由规则
├── README.md
├── LICENSE                           # MIT License (Copyright 2026 YanChunqiu)
├── requirements.txt
├── .gitignore
├── references/
│   ├── logic-and-prose.md            # 自主页数、双轨密度、deck_plan、反设问标题与去 AI 腔规范
│   ├── visuals-and-balance.md        # 统一明度基底、深墨正文、图表规范与引擎适配规则
│   ├── audit-and-qa.md               # Gate 1 + Gate 2（2 轮上限 + 诊断卡）终检规范
│   └── companion-setup.md            # 关联技能自助部署引导（供 Agent 与用户参考）
└── scripts/
    ├── lint_deck.py                  # P0/P1 确定性 CLI 质检器（支持 PPTX / HTML）
    ├── pptx_helpers.py               # python-pptx 语义字号、OOXML 上下标、三线表与公式渲染
    └── render_preview.py             # 跨平台 PPTX → PDF → PNG + 接触表渲染器
```

---

## 致谢与参与贡献（Credits & Acknowledgements）

- **作者 / 维护者**：**YanChunqiu**
- **AI 协作与审计参与**：
  - **氖猫猫（Gemini Neon High）**：承担 4 轮独立只读代码与跨引擎全身体检审计，定位并推动修复了 `WASHED_OUT_BODY` 跳过 P0 检测、`tcPr` XML 子节点顺序、`<a:defRPr>/<a:ea>` 漏检、`lint_html` 与 `yu-apple` 模板对齐、`ppt-master` 备注冲突、组合框坐标换算及文案正则精准度等多项关键问题。
  - **氦猫猫（Gemini Helium Medium）**：承担零提示真实案例盲测（`测试.pptx` 全稿优化与第 2/12 页定向改写），验证了本技能组在中等推理强度下的稳定交付能力。
- **生态协作项目**：感谢上表 6 个 MIT 开源项目的作者（Hugo He、廷宇、Cathryn Lavery、歸藏、Hardik Pandya、Adkid-Zephyr）。本仓库为松耦合路由协作，不包含上述项目源码。

---

## License

[MIT License](LICENSE) © 2026 **YanChunqiu**
