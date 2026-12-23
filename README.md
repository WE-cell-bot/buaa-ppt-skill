# buaa-ppt

**北航组会 / 学术汇报 PPT 技能（DeepSeek Harness skill）**——按北航模板生成**完全可编辑**的 `.pptx`：北航蓝 + 白、中文微软雅黑、英文/数字 Arial、自动页码、双机构标识、大色块版式库与长汇报轮换规则。

> 这是一个 [DeepSeek Harness](https://github.com/deepseek-ai/deepseek-harness) 的 **skill**（`SKILL.md` + 脚本 + 资产），不是 `.pptx` 模板本身。

## 特性

- **可编辑**：所有文字、表格、图表都用 `python-pptx` 原生对象生成，不是整页贴图。
- **版式令牌**：13.333 × 7.5 in（16:9）；主蓝 `#103775`、校徽蓝 `#005199`、正文黑 `#16202E`、浅蓝底 `#F1F4F9`、分隔线 `#D5DCE6`。
- **字体**：中文微软雅黑、英文与数字 Arial；每个 run 同时设置 `latin` / `ea`。
- **字号**：页眉 33 / 28 / 26 / 24 / 22 自适应，正文 ≥ 18，图注 14–16，页码 24。
- **页眉**：单行「章节号 + 标题」，同字号同色深蓝；标题过长时在标点处折两行。
- **无灰字**：文字只用黑、深蓝、白；深蓝底上自动白字。
- **页码**：除封面外右下角 `02`、`03`……（24pt 粗体 Arial，`#103775`）。
- **双标识**：正文页右上角为天目山实验室 logo + 北航校徽；封面用校徽校名组合图。
- **版式库**：三栏对比、四步流程、2×2 矩阵、图文、数字页、整宽分隔带；10 页以上按规则轮换，同一版式不连续超过 2 页。
- **硬性规则**：封面之后直接进正文，不做章节过渡页；无页脚；不堆小图标/小色块。

## 目录结构

```
buaa-ppt/
├── SKILL.md                 # 技能正文：规则 + 版式配方 + 质检清单
├── assets/
│   ├── cover.pptx           # 只保留封面的模板（已剥离 48MB 内嵌字体）
│   ├── emblem.png           # 北航校徽
│   ├── lab_logo.png         # 天目山实验室 logo
│   └── buaa_lockup.png      # 校徽校名组合图（封面用）
├── references/
│   └── layout.md            # 实测色值、字号、坐标记录
└── scripts/
    └── deck.py              # 版式骨架（Deck 类）
```

## 安装

把整个目录放到 DeepSeek Harness 的用户级技能目录：

```
~/.dsh/skills/buaa-ppt/
```

```bash
git clone <this repo> ~/.dsh/skills/buaa-ppt
```

技能会被自动发现（文件监听），不需要重启。之后在对话里说「做组会汇报 PPT」「按北航模板做学术 PPT」即可触发；也可以显式输入 `/buaa-ppt`。

> 也可以不装进 DSH，直接 `sys.path.insert(0, "<repo>/scripts")` 使用 `deck.py`（需要 `python-pptx`）。

## 用法

```python
import sys
sys.path.insert(0, r"<repo>/scripts")
from deck import Deck

d = Deck()
d.cover("SiC/SiC 复合材料界面设计",
        "Interfacial Design of SiC/SiC Composites",
        "郭永阔", "材料工程", "2026 年 11 月 17 日")

s = d.page("01 研究背景", "界面层是强韧平衡的第一性变量")
d.bullets(s, ["要点一……", "要点二……", "要点三……"])
d.takeaway(s, "所以：先定界面目标区间，再选基体工艺。")
d.save("out.pptx")
```

### 版式方法

| 方法 | 用途 |
|---|---|
| `page(section, title)` | 新正文页：页眉 + 双标识 + 自动页码 |
| `bullets / card / kpi / takeaway / note` | 基本内容块 |
| `table / chart` | 原生表格、柱状/折线图 |
| `panel(...)` | 大色块面板（light / white / dark） |
| `columns([(标题, 正文), ...])` | 三栏对比 |
| `steps([(标题, 正文), ...])` | 四步流程（编号 01–04） |
| `quad([...])` | 2×2 矩阵 |
| `band(text)` | 整宽深蓝分隔带 |
| `focus(caption, notes)` | 左大图 + 右要点 |
| `kpi_row([(数值, 说明), ...])` | 三个大数字 |

## 品牌声明

`assets/` 中的北航校徽、校名、天目山实验室 logo 版权归各自权利人所有，此处仅用于北航校内汇报与学术交流；公开分发或商用前请确认获得授权。

## 参考

版式实测自三份北航汇报 PPT（北航模板、第二次汇报、第四次组会汇报），参考文件不随仓库分发，测量记录见 `references/layout.md`。
