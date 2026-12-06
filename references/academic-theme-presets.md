# 内置学术配色方案库

主流程选用内置风格时，从以下五套方案中选取一套，将其色值写入共享的 `theme.py`。

## 色彩角色分配铁律

- `primary`：页标题、编号胶囊、核心框架、页码底色。
- `secondary`：次级模块区分、流程分支、图表第二序列。
- `accent`：全页占比 ≤ 10%，仅用于难点关键词、最优指标数字、关键高亮。
- `bg` 恒为 `#FFFFFF`；`card_bg` 用于一级模块浅底；`highlight_bg` 用于公式框/核心规律底纹。

## 五套内置学术配色方案（可直接写入 `theme.py`）

```python
ACADEMIC_THEMES = {
    # 方案一：深海航天蓝（默认 · 航空航天/机械控制/国防科研/重大项目验收）
    "aero_navy": {
        "bg": "#FFFFFF",
        "primary": "#164FA2",
        "secondary": "#4B6685",
        "accent": "#B4651D",
        "card_bg": "#F2F6FA",
        "highlight_bg": "#FDF6EC",
        "border": "#C9D8E8",
        "text_main": "#1E293B",
        "text_muted": "#526071",
    },
    # 方案二：沉静松墨绿（AI/算法建模/顶会答辩/极简清冷科研风）
    "pine_slate": {
        "bg": "#FFFFFF",
        "primary": "#14453D",
        "secondary": "#3B7A72",
        "accent": "#B86B2B",
        "card_bg": "#F3F7F5",
        "highlight_bg": "#FBF5EE",
        "border": "#C6DAD4",
        "text_main": "#1F2927",
        "text_muted": "#5A6B67",
    },
    # 方案三：科研石墨钴（计算机/数据科学/数字孪生系统架构）
    "graphite_cobalt": {
        "bg": "#FFFFFF",
        "primary": "#1E293B",
        "secondary": "#2563EB",
        "accent": "#C2410C",
        "card_bg": "#F8FAFC",
        "highlight_bg": "#FEF3E8",
        "border": "#CBD5E1",
        "text_main": "#0F172A",
        "text_muted": "#64748B",
    },
    # 方案四：典雅青灰（学位答辩/基金申请/高校综合学术评审）
    "slate_grey": {
        "bg": "#FFFFFF",
        "primary": "#2D4554",
        "secondary": "#5A7282",
        "accent": "#B5824C",
        "card_bg": "#F2F6F8",
        "highlight_bg": "#FAF3E8",
        "border": "#CAD5DC",
        "text_main": "#1E252A",
        "text_muted": "#53626D",
    },
    # 方案五：端庄红金（重大成果汇报/国家级项目结题/评优与报奖答辩）
    "crimson_gold": {
        "bg": "#FFFFFF",
        "primary": "#BA1A22",
        "secondary": "#946A42",
        "accent": "#C59246",
        "card_bg": "#FAF5F3",
        "highlight_bg": "#FCF6E8",
        "border": "#E0D2C5",
        "text_main": "#261E1E",
        "text_muted": "#665A58",
    },
}
```
