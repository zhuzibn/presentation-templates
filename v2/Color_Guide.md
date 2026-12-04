# 演示文稿与科研图配色 / Presentation and research figure colors

这套模板以白底、深蓝主题为主；科研提供中英文，管理仅提供中文。红色版本与英文管理版本保存在 [backup/](backup/README.md)，不再维护。建议将“学校 / 实验室视觉风格”与“数据的颜色编码”分开：标题和少量强调文字使用主题色；数据系列使用固定的蓝、朱橙、青绿、紫红顺序。

Research CN/EN and management CN use white canvases with a navy theme. Retired red and English management variants are preserved in [backup/](backup/README.md). Use navy for headings and occasional emphasis, and a separate, consistent color mapping for scientific data.

## 1. 文字与页面 / Text and canvas

| 用途 / Use | HEX | RGB (0–255) | 建议 / Recommendation |
|---|---|---|---|
| 背景 / Background | `#FFFFFF` | 255, 255, 255 | 白底 / White |
| 正文、公式、坐标 / Body, equations, axes | `#222222` | 34, 34, 34 | 默认文字色 / Default text |
| 图注、引用 / Captions, references | `#595959` | 89, 89, 89 | 次级信息 / Secondary information |
| 科研深蓝主题 / Research blue theme | `#092E77` | 9, 46, 119 | 标题栏、表头与重点文字 / Banner, table headers and emphasis |
| 管理深蓝主题 / Management blue theme | `#092E77` | 9, 46, 119 | 标题、表头、关键数值 / Titles, table headers, key values |
| 辅助底色 / Supporting fill | `#F4F5F6` | 244, 245, 246 | 少量使用 / Use sparingly |
| 网格 / Grid | `#D7DADD` | 215, 218, 221 | 细而浅 / Thin, subdued |

建议：每页只强调少量关键词或一个关键结论；不要把整段正文染成主题色。中文用微软雅黑，英文用 Calibri；标题约 28–32 pt，正文 22–26 pt，图内标注及图注优先达到 14–18 pt（以最终投影尺寸检查）。长标题换行或缩短，不压缩正文。

Suggested sizes: titles 28–32 pt, body 22–26 pt, and plot labels/captions preferably 14–18 pt at the final slide size. Use Microsoft YaHei for Chinese and Calibri for English. Emphasize a few words or one finding, keeping equations and units dark. Shorten long titles instead of shrinking the body.

页脚来源说明与页码统一约 16 pt；所有模板均不再显示左下角的学校 / 实验室 / 机构汇报标签。保留页面内的来源说明及右下角自动页码。

Source/footer lines and page numbers use approximately 16 pt. All templates omit the lower-left institutional label; slide-specific source notes and automatic page numbers remain.

### 科研深蓝主题 / Research blue theme

科研蓝版保留原版布局与标识颜色，将原红色标题栏、表头及重点文字改为深蓝 `#092E77`。标题栏末端渐变至浅蓝 `#A8BDE2`；主题强调色及版式占位符默认颜色同步更新。科学图片、图表系列和色图示例保持原样；第 16 页的主题色示例标明对应的 HEX 值。

The blue research variant preserves the original layout and logo colors, replacing red banner, table-header and emphasis colors with navy `#092E77`. The banner fades to pale blue `#A8BDE2` at its right edge. Theme accents and layout placeholder defaults match the new palette. Scientific images, chart-series colors and colormap examples remain unchanged; slide 16 labels the selected theme's HEX value.

### 管理模板的重点层级 / Management emphasis

中文管理模板以白底、深灰正文（`#222222`）为主。主题色保留在封面、页标题和表头；正文中的目标、里程碑、总结与提纲序号使用深灰，通过字号与粗体建立层级。证据页只给关键结果数值着色，标签和说明保持深灰。总览页默认只强调年度目标达成率，填写时可将强调转移到最重要的一项指标，不要同时给所有数字着色。

The Chinese management template uses white backgrounds and dark body text (`#222222`). Keep theme color on the cover, slide titles and table headers. Use size and bold weight for objectives, milestones, summaries and agenda numbers. On evidence pages, color only the key result value, keeping its label and explanation dark. The overview highlights annual target attainment by default; move the emphasis to the most important metric for the actual report instead of coloring every number.

主题色同步到 PowerPoint 主题、版式与占位符默认样式。图表系列颜色与主题色分开，保留原有数据颜色和学校标识。普通页面不额外使用 QB 的电路装饰或大幅蓝色正文。

Theme color is also applied to PowerPoint theme accents, layouts and placeholder defaults. Chart series keep their independent color mapping; the supplied university logo is preserved. The template uses the existing management layout without QB's circuit decoration or extensive blue body text.

## 2. 离散数据系列 / Discrete data series

| 顺序 / Order | 颜色 / Color | HEX | RGB (0–255) | 配套标记 / Marker |
|---|---|---|---|---|
| A | 蓝 / Blue | `#0072B2` | 0, 114, 178 | 实线 + 圆点 / Solid + circle |
| B | 朱橙 / Vermillion | `#D55E00` | 213, 94, 0 | 虚线 + 方块 / Dashed + square |
| C | 青绿 / Bluish green | `#009E73` | 0, 158, 115 | 点划线 + 三角 / Dash-dot + triangle |
| D | 紫红 / Reddish purple | `#CC79A7` | 204, 121, 167 | 点线 + 菱形 / Dotted + diamond |
| 基准 / Reference | 灰 / Gray | `#777777` | 119, 119, 119 | 细虚线 / Thin dashed line |

这些颜色选自 Okabe–Ito 配色。不同线型、标记或直接标签应与颜色一起使用；不要仅靠颜色区别曲线或状态。紫红更适合线条或较大的标记，不建议作为白底上的小字号正文色。参见 [Okabe 与 Ito 的 Color Universal Design](https://jfly.uni-koeln.de/color/)。

These colors are selected from the Okabe–Ito palette. Combine colors with line styles, markers or direct labels; color alone should not carry the distinction. Purple is better used for lines and substantial markers than small text on white. See [Okabe and Ito, Color Universal Design](https://jfly.uni-koeln.de/color/).

建议给你的科研图固定映射：两组实验条件优先蓝 / 朱橙；三个磁化分量可约定 $m_x$ 蓝、$m_y$ 朱橙、$m_z$ 青绿，并在整个报告中保持不变。同一条件的实验与模拟沿用同色，以散点 / 实线区分。若领域或论文已定义颜色含义，优先保留其含义并写清图例。

For your research, a useful convention is blue / vermillion for two conditions, or blue / vermillion / green for $m_x$, $m_y$, $m_z$. Keep this mapping throughout the report. Use the same hue for experiment and simulation of one condition, distinguishing points from fitted/model lines. Preserve established field-specific meanings when applicable.

## 3. 连续数值、正负与角度 / Magnitude, signed values and angles

| 数据 / Data | 建议 / Suggested choice | 使用要点 / Usage |
|---|---|---|
| 强度、概率、温度等有序量 / Ordered magnitude | `viridis` 或 / or `cividis` | 顺序色图；标明数值与单位 / Sequential; label values and units |
| 围绕零变化的差值、带符号分量 / Signed change around zero | 如 / e.g. `RdBu_r` | 发散色图；零点放在中性中心 / Diverging; neutral center at zero |
| 相位、方位角 / Phase, azimuth | 如 / e.g. `twilight` | 循环色图；首尾连续 / Cyclic; endpoints join |
| 不同材料、样品、状态 / Unordered categories | 上表离散色 / Discrete palette above | 不把颜色顺序误当作数值大小 / Do not imply magnitude |

色图类型应匹配数据语义；比较面板尽可能共用颜色范围。以零为中心比较正负幅值时，可使用对称范围 $[-a,a]$；若有科学理由采用非对称范围，应明确标注。不要默认用彩虹色表示定量强度。模板中的色条仅是离散示意，实际作图请使用连续色图。依据：[Matplotlib 官方色图指南](https://matplotlib.org/stable/users/explain/colors/colormaps.html)。

Match the map to the variable and use shared color limits across comparable panels. Symmetric limits $[-a,a]$ help compare signed magnitudes around zero; disclose a scientifically justified asymmetric scale. Avoid rainbow as the default for quantitative intensity. The template’s strips are schematic; use continuous maps for actual plots. See [Matplotlib’s colormap guide](https://matplotlib.org/stable/users/explain/colors/colormaps.html).

## 4. 使用前检查 / Before presenting

- 同一变量跨图、跨页同色；图例说明具体变量和单位。 / Keep mappings consistent and label variables and units.
- 在最终页面尺寸检查线宽、字号、标记与色条；建议从 1.5–2.5 pt 线宽开始。 / Check at final slide size; 1.5–2.5 pt lines are a useful starting point.
- 用灰度预览检查曲线能否靠线型和标记区分。 / Check whether line styles and markers remain distinct in grayscale.
- 使用真实数据替换所有示例，并删除模板说明页。 / Replace synthetic data and remove instructional slides.

研究模板第 15–16 页提供可编辑的色块与图表示例。 / Research slides 15–16 contain editable swatches and chart examples.
