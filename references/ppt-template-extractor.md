# 模板解析与风格提取

根据输入类型执行对应步骤。PPTX 可读取实际母版和布局，截图可提取可见样式。

## 执行步骤

1. **`.pptx` 文件路径 / 上传文件（优先代码探测）**：
   - 运行 Python 脚本读取底层 XML 与母版结构：
     - **画布尺寸**：`prs.slide_width`、`prs.slide_height`（转为英寸）。
     - **主题色板**：解压读取 `ppt/theme/theme1.xml` 的 `a:clrScheme`（提取 `dk1`、`lt1`、`dk2`、`lt2`、`accent1`–`accent6` 精确 HEX）。
     - **字体方案**：读取 `a:fontScheme` 中的 `a:ea`（中文）与 `a:latin`（英文）字体；若原模板中文字体为宋体或非学术艺术字，提示并回退至 `思源黑体` / `微软雅黑`。
     - **版式与避让区**：遍历 `slide_layouts` 索引与 `slide_masters` 中固定的 Logo、页眉饰条、页脚区域，写入 `reserved_zones_in`。
   - **从模板新建时的继承策略**：主生成脚本必须通过 `Presentation("<template_path>")` 加载原模板，清空示例页后在原母版上新增页面，直接保留母版 Logo 与页脚。局部改稿在现有演示文稿的副本上编辑指定页，保留其余页面。
2. **参考截图输入**：
   - 视觉提取主色、辅色、强调色与卡片底色 HEX，识别分栏结构与组件形态，输出等效 `style_spec.yaml`。
3. **学术降噪校正**：
   - 若原模板含厚重阴影或高饱和渐变背景，仅继承其主色、字体、Logo 与页眉页脚骨架，正文卡片区仍执行极简白底/浅底与细描边规范。

## 输出格式（`style_spec.yaml`）

```yaml
source: "user_template"
template_path: "<本地路径或上传文件临时路径>"
canvas_in: { width: 13.333, height: 7.500 }
selected_layout_idx: 6  # 优先空白或仅标题版式
colors:
  background: "#FFFFFF"
  primary: "#XXXXXX"
  secondary: "#XXXXXX"
  accent: "#XXXXXX"
  card_bg: "#XXXXXX"
  card_border: "#XXXXXX"
  text_main: "#XXXXXX"
  text_muted: "#XXXXXX"
typography:
  font_zh: "提取或校正后的学术中文字体"
  font_en: "提取或校正后的学术英文字体"
reserved_zones_in:

- { name: "logo", left: 0.0, top: 0.0, width: 0.0, height: 0.0 }
```
