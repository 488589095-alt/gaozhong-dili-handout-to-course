# style_form.md — 地理课件全局样式表单（人读版，机器读见 style_form.json）

> 唯一样式来源：渲染一律查 style_form.json，**禁止 build_pptx.py 里写死字号/颜色**。
> 值来自参考PPT「第2讲季风环流」逐 run 拆解。

## 画幅
- **4:3 = 10 × 7.5 英寸**（非 16:9）。

## 字体
| 用途 | 中文(ea) | 西文(latin) |
|---|---|---|
| 标题/题干/选项/答案 | 华文中宋 | STZhongsong |
| 材料/语境 | 楷体 | KaiTi |
| 页码标 | 微软雅黑 | Arial |

## 颜色
| token | 值 | 用途 |
|---|---|---|
| ink | 000000 | 正文 |
| red | FF0000 | 题源 / 参考答案标题 / 选择题正确答案 |
| gray | 595959 | 页码标 |
| ai | C00000 | AI 生成"待师审"标注 |

## 各样式键（styles）
| key | sz | bold | color | ea | align | 用途 |
|---|---|---|---|---|---|---|
| cover_title | 36 | - | ink | 华文中宋 | center | 封面/结束大字 |
| kaodian_title | 36 | - | ink | 华文中宋 | center | 考点分隔 |
| tier_title | 36 | - | ink | 华文中宋 | center | 难度档分隔 |
| page_label | 10 | - | gray | 微软雅黑 | right | 右上「讲义第NNN页」 |
| source | 20 | - | red | 华文中宋 | left | 题源 |
| material | 20 | - | ink | 楷体 | left | 材料/语境(长则自适应缩字,下限12) |
| stem | 20 | - | ink | 华文中宋 | left | 题干/小问 |
| option | 20 | - | ink | 华文中宋 | left | ABCD 选项 |
| answer_label | 20 | - | red | 华文中宋 | left | 【答案】【解析】/参考答案 |
| answer_body | 20 | - | ink | 华文中宋 | left | 答案正文 |
| answer_correct | 20 | bold | red | 华文中宋 | left | 选择题正确选项字母 |
| ai_note | 12 | - | ai | 楷体 | left | （AI 生成 · 待老师审核修改） |

## 行距（参考PPT 实测，已写入 styles.*.ls）
- 题源 / 材料 / 题干 / 选项 / 答案正文 = **1.5 倍**（`p.line_spacing = 1.5`）
- 页码标 / 「参考答案」标题 = **1.0**

## 选项横向分组（避免竖排出框，build 内置逻辑）
- 去空格后最长选项内容 ≤4字 → **4个/行**；≤9字 → **2个/行**(A B / C D)；否则 1个/行
- 行内用制表符分列；揭示页正确选项单独染红(`answer_correct`)

## 难度星
- 内联题干首行末尾，蓝 4B8DB5（`stars` 样式 sz18），星数按参考逐页(基础3/能力4)
- **禁止用浮动星形**（绝对坐标对不齐文本流，会偏移/重叠）

## 槽位坐标
- **几何由 layout.json 逐页驱动**（`extract_layout.py` 抓参考PPT 精确坐标）；build 缺角色时用内置 DEF 兜底
- `template_spec.json` 仅留作 DEF 兜底坐标的文档参考，**不再被 build 加载**（已被 layout.json 几何复刻取代）
