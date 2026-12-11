# zjj-slidecraft

一套高辨识度、可稳定复现的**学术汇报 PPT 制作 Agent Skill**（基于 `python-pptx` + `matplotlib`），适用于课程汇报、文献计量分析、组会展示、开题/中期/答辩等学术场景。

## 核心特性

1. **顶部无缝阴影阶梯导航栏**：零缝隙拼接、全块统一右下 45° 外阴影（`outerShdw`）、**从右向左逐层置顶（Z-Order）**，实现立体阶梯投影效果。
2. **5 档固定字号模板（零例外）**：全篇严格锁定 `36 / 22 / 18 / 15 / 12 pt` 五档字号，彻底杜绝零散字号导致的视觉杂乱。
3. **双轨学术字体**：中文统一 `微软雅黑`（显式写入 `<a:ea typeface="微软雅黑"/>` 防止 Windows PowerPoint 回退宋体），英文/数字/期刊/出处统一 `Times New Roman`。
4. **防孤立标点自适应结论条**：底部深蓝 Takeaway 结论条自动测算等效汉字宽度，严防孤立标点或尾巴字独占第二行，并在双行时自动增高与留白。
5. **卡片垂直居中填满**：卡片多条要点默认垂直居中 + 舒展行距（`1.30–1.40`），消除下方大片空白。
6. **全篇原生平滑切换（Morph）+ 自动质量审计**：每页自动写入 PowerPoint OOXML 平滑切换（含 `fade` 降级），交付前调用 `audit_pptx()` 一键检查字号、边界、留白、切换与演讲稿备注。

## 目录结构

```text
zjj-slidecraft/
├── SKILL.md                  # Agent 触发说明与完整排版规范
├── scripts/
│   └── slidecraft_base.py    # 可复用 python-pptx 组件库 + audit_pptx() 自动审计器
├── README.md
├── LICENSE
└── .gitignore
```

## 安装与使用

### 作为 Agent Skill 安装

将本仓库克隆到你的全局 Skills 目录（支持 Antigravity / Claude Code / Codex 等支持 Agent Skills 的工具）：

```bash
git clone https://github.com/Zipeter/zjj-slidecraft.git ~/.agents/skills/zjj-slidecraft
```

安装后，在任意新对话中只需说：
> “用 `zjj-slidecraft` 帮我做一份学术汇报 PPT”

Agent 便会自动读取 `SKILL.md` 并调用 `scripts/slidecraft_base.py` 生成风格统一、通过质量审计的 `.pptx`。

### 直接在 Python 脚本中复用组件

依赖环境：`Python 3.10+`、`python-pptx`（绘图可选 `matplotlib`）。

```python
import sys
sys.path.insert(0, "scripts")
import slidecraft_base as sb

prs = sb.new_deck()
s1 = sb.add_morph_slide(prs)
sb.add_nav_bar(
    s1,
    nav_items=["背景与数据", "方法设计", "核心结果", "总结展望"],
    active_idx=0,
    page_num=1,
    total_pages=8,
    badge_top="WEF",
    badge_sub="水 · 能 · 粮",
    footer_right="Data Source: Web of Science Core Collection",
)
sb.add_takeaway_banner(s1, [
    ("核心结论：", True),
    ("本页展示了基于统一 5 档字号与平滑切换的标准版式。", False),
])
prs.save("demo.pptx")

# 交付前自动审计
print(sb.audit_pptx("demo.pptx"))
```

## License

MIT License
