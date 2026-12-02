# Editorial PPT Skill · 高审美 AI 课件与研报 PPT 创作技能

> **出品：激波之影 · 杨彧鑫AI**  
> 一套**跨平台、跨智能体**的高审美 PPT 创作技能包：内置 3 套严选配色主题、10 种防疲劳版式蓝图、12 条视觉排雷红线，以及「环境自动探测 → 定制高清数据图 → 原生可编辑 PPTX → 真实渲染逐页视觉审稿」四步闭环。

---

## 一、核心亮点

- **告别「AI 丑模板」**：内置 **3 套高审美设计系统**，无廉价蓝紫渐变、无系统杂乱 Emoji：
  - **主题 A（默认）· 编辑部研报风**：暖白纸感 `#F7F5F0` × 深曜石黑 `#0F1117` × 赤陶红（直播讲课、行业复盘、知识付费首选）
  - **主题 B · 极简商务蓝白**：雾灰白 × 深海海军蓝 × 科技蓝（企业汇报、B 端售前方案、政企提案首选）
  - **主题 C · 暗夜发布会黑金**：深碳黑 × 暖香槟金 × 冰川蓝（新品发布、融资路演、大屏主舞台首选）
- **跨电脑不翻车**：内置零依赖 `scripts/check_env.py`，开工前自动探测 Windows / macOS / Linux（含云电脑沙盒）的本机中文字体、Node/Python 依赖与渲染引擎，自动优雅降级，绝不硬编码不存在的字体。
- **视觉审稿闭环**：内置 `scripts/export_preview.py`，自动将每页 PPT 渲染为 PNG 并让 AI 逐页看图挑错（消灭文字溢出、中文误回退宋体、单字孤标点换行等常见车祸）。
- **支持无损增量加工**：内置 `scripts/add_branding.py`，在你手动删改 PPT 后，一键追加出品方署名并校准页码，100% 保留手工编辑。

---

## 二、30 秒快速安装与使用

本仓库遵循通用 **Agent Skills 标准目录结构**，支持 **GrokBot、Codex、WorkBuddy、Claude Code、Antigravity、Cursor** 等主流智能体：

### 方式 1：一句话丢给智能体直接用（最省心，适合 GrokBot / WorkBuddy / Codex）
把仓库地址直接发给你的智能体：
> 「请先克隆并学习 `https://github.com/yyx20202020/editorial-ppt-skill` 里的 `SKILL.md` 及 `references/` 规范，然后严格按里面的四步流程，根据我下面给的资料做一份高审美 PPT。」

### 方式 2：一键安装为全局技能（适合 Codex / Claude Code / Antigravity / Cursor）

```bash
# 方式 A：使用 Agent Skills CLI（若已安装）
npx skills add yyx20202020/editorial-ppt-skill

# 方式 B：直接 git clone 到全局技能目录（通用最稳）
git clone https://github.com/yyx20202020/editorial-ppt-skill.git ~/.agents/skills/editorial-ppt-skill
```

> Windows PowerShell 快捷克隆命令：
> ```powershell
> git clone https://github.com/yyx20202020/editorial-ppt-skill.git "$env:USERPROFILE\.agents\skills\editorial-ppt-skill"
> ```

---

## 三、目录结构

```text
editorial-ppt-skill/
├── SKILL.md                   # 主技能指令（AI 读取的核心 SOP 与降级决策树）
├── README.md                  # 使用指南（本文件）
├── LICENSE                    # MIT 开源协议
├── references/
│   ├── design-systems.md      # 3 套配色主题 + 跨平台字体映射 + 字号留白令牌
│   ├── layout-patterns.md     # 10 种防疲劳页面版式蓝图
│   └── qa-checklist.md        # 12 条视觉自检排雷红线
└── scripts/
    ├── check_env.py           # 跨平台环境探测器（Win / Mac / Linux 云沙盒通用）
    ├── export_preview.py      # 跨平台逐页转 PNG 出图器（PowerPoint COM / LibreOffice）
    └── add_branding.py        # 已有 PPT 无损加出品方署名 + 自动校准页码
```

---

## 四、直接抄作业的 3 句实战提示词

1. **直播讲课 / 趋势分享（默认研报风）**
   > 「使用 `editorial-ppt-skill`，根据下面资料制作一套 15~20 页的直播讲课 PPT，默认用【主题 A：编辑部研报风】，每页配口语化演讲备注，每页页脚加上【出品：XXX】，完成后导出预览图逐页自检并修掉所有排版问题。」
2. **企业汇报 / 发布会切换主题**
   > 「使用 `editorial-ppt-skill`，把这份方案做成给客户看的提案 PPT，配色选用【主题 B：极简商务蓝白】（或【主题 C：暗夜发布会黑金】），关键数据做成高清对比图。」
3. **手工改完 PPT 后无损加署名 + 校页码**
   > 「我手动删改了这份 `xxx.pptx`，请用 `editorial-ppt-skill/scripts/add_branding.py` 在不破坏我原有修改的前提下，给每页加上【出品：XXX】并重新校准连续页码。」

---

## 五、环境说明

- 智能体开工前会自动运行 `python scripts/check_env.py`，按你的机器环境自动选择最优链路（Node `pptxgenjs` / Python `python-pptx`；Playwright SVG 图表 / `matplotlib` / 原生矢量；Windows PowerPoint COM / LibreOffice + `pdftoppm`）。
- **想要体验最完整的逐页视觉自检**：Windows 装有 Microsoft PowerPoint 即自动生效；Mac / Linux / 云电脑推荐安装 `LibreOffice` + `poppler`（`pdftoppm`）。
