---
name: gaozhong-dili-handout-to-courseware
description: 北京高中地理「讲义 docx + 参考PPT → 课件 pptx」生成 skill（第2讲季风环流 case 跑通，79页与参考PPT精确对齐）。地理讲义是多讲合集且无答案、图密集(地图/统计图)、图以 VML imagedata 内嵌；无独立PPT模版——参考PPT(该讲定稿课件)同时充当结构蓝图+样式来源+主观题答案/页码三重来源被拆解。按考点→难度档(基础巩固/能力拔高/高考演练)→题分页，选择题/主观题均"题目页→揭示(答案)页"两页式、逐考点流水题号。主观题参考答案从参考PPT harvest(真值)，选择题答案+解析讲义/PPT均无→AI生成并标"待师审"+出审核清单。当用户提到"地理讲义转课件"、"高中地理出课件/做PPT"、"季风/气候/区域地理讲义转PPT"、"第N讲地理课件"时使用。注意与 handout-to-courseware(小学数学)、yuwen-(语文)、gaozhong-yingyu-(英语)、gaozhong-huaxue-(化学)、gaozhong-wuli-(物理)区分：高中地理用这个。
---

# 北京高中地理 · 讲义 → 课件 PPT（v1）

```
参考PPT.pptx ─extract_layout──▶ layout.json(全页逐元素精确几何·恒sz20)            ← 阶段0「几何复刻底图」
参考PPT.pptx ─拆解─▶ style_form.json + 标杆蓝图_dili.md                            ← 阶段0「样式+蓝图」
讲义(学生版).docx ─extract_handout──▶ content.json(A:题/材料/选项/图/拍平小问)   ┐
参考PPT.pptx     ─extract_answers──▶ answers.json(A:主观题答案harvest + 页码映射) ┼─ build_pptx ─▶ 课件.pptx
AI(选择题缺口)   ─────────────────▶ ai_scaffold.json(选择答案+解析,"待师审")      ┘  (--ref底板+--layout几何复刻)
                                                              dump_pptx ─▶ 对照标杆蓝图_dili 校对(阶段4)
```

## 排版铁律：几何复刻（核心，勿改回固定槽位）
参考PPT 是**人工逐页排版**(非固定模版)：字号**恒 sz20**，但材料宽/题干Y/图位/星数**逐页不同**
(题干在配图下方→图高不同则题干Y不同；无侧图时材料用满宽 W9.71；难度星基础3颗/能力4颗)。
故 build **按页序 1:1 复刻 layout.json 的精确坐标回填内容**，字号固定取自 layout(恒20)、**不做自适应缩放**、
图按参考图矩形放、星按参考原位放 → 杜绝"忽大忽小/重叠/出框"。固定槽位法已废弃(必然重叠)。

## 关键特殊点（与其他学科 skill 的差异）
1. **无独立PPT模版**：参考PPT = 该讲定稿课件，被拆成「样式表单 + 虚拟模版槽位 + 全页蓝图 + 主观题答案/页码」四类文本资产；纯 textbox 重建，不克隆。
2. **4:3 画幅**（10×7.5），非 16:9。
3. **讲义无答案**（学生版docx 命中0、定稿PDF 为纯扫描图无文本层）→ 主观题答案从参考PPT harvest(真值)，选择题答案+解析 AI 生成(待师审)。
4. **图密集且为 VML imagedata 内嵌**（GUID 式 rId）→ 富抽取器兼容 VML+DrawingML，按文档流就近绑题；地理图是内容图，必须随题落页。
5. **多讲合集**：`--lecture N` 定位讲次区段。

## 三铁律
1. 讲义有的内容 100% 转入，按 style_form 样式、对齐参考PPT蓝图（只取「会运用」题目，知识讲解不进，严格对齐参考PPT取材）。
2. 讲义/参考PPT 都没有、教学必需的（选择题答案/解析）→ AI 生成并标"待师审"，逐项进《AI生成内容审核清单.md》；测评/页码以外人工增量不臆造。
3. 没有图就不插图（只用讲义自带题图，VML/DrawingML 均抽）。

## A/B/C 内容来源配方
| 来源 | 判定 | 内容 |
|---|---|---|
| **A 讲义直出** | docx 有 | 封面信息/考点名/难度档/题源/材料(楷)/题干+选项/小问/图 |
| **A′ 参考PPT harvest** | 参考PPT 有文本 | 主观题参考答案(真值) / 每题「讲义第NNN页」页码 |
| **C AI 生成** | 都没有但教学需要 | 选择题【答案】+【解析】（标"待师审"，图判读题更需人工核对）|

## 执行流程
```bash
SKILL={SKILL_DIR}; O=output/handout-to-courseware-dili/<讲次>

# 阶段0【Gate·必做】拆参考PPT
#  ① 几何：extract_layout.py → $O/layout.json（全页逐元素精确坐标，build 复刻底图，★必需★）
#  ② 样式：extract_styles.py → 人工 curate references/style_form.json（字体/颜色，恒 sz20）
#  ③ 蓝图：blueprint_benchmark.py → references/标杆蓝图_dili.md（逐页角色/来源A·A′·C）
python3 $SKILL/scripts/extract_layout.py "<参考PPT.pptx>" -o $O/layout.json
python3 $SKILL/scripts/blueprint_benchmark.py "<参考PPT.pptx>" -o $O/标杆蓝图_raw.txt

# 1. 解析讲义（定位讲次 + 抽题/材料/选项/图，VML imagedata 兼容）
python3 $SKILL/scripts/extract_handout.py "<讲义学生版.docx>" --lecture <N> -o $O/

# 2. harvest 主观题答案 + 页码（从参考PPT）
python3 $SKILL/scripts/extract_answers.py "<参考PPT.pptx>" -o $O/answers.json

# 3. AI 生成选择题答案+解析 → $O/ai_scaffold.json（schema 见 references/content_schema.md）
#    ⚠️ 全部标"待师审"，逐项进《AI生成内容审核清单.md》；图判读题标 fig_dependent

# 4. 渲染（几何复刻：--layout 精确坐标 + --ref 底板继承母版边框/logo/老师立绘；不自适应）
python3 $SKILL/scripts/build_pptx.py \
  --content $O/content.json --answers $O/answers.json --ai $O/ai_scaffold.json \
  --layout $O/layout.json --ref "<参考PPT.pptx>" \
  --style $SKILL/references/style_form.json -o "$O/<讲次>_课件.pptx"

# 5. 校对：内容页数==layout页数(否则告警)；逐页几何=参考(材料宽/题干Y/图位/星数)；字号恒20无缩放；
#    选择题揭示页正确选项标红+解析入备注；图都落页、星不重叠
python3 $SKILL/scripts/dump_pptx.py pptx "$O/<讲次>_课件.pptx" -o $O/dump.txt
```

## 三个人工 Gate
1. `slide_structure.json` 页序+角色 → 老师确认结构
2. 《AI生成内容审核清单.md》→ 老师审选择题答案/解析（图判读题重点核对）
3. 成片 PowerPoint 逐页核对换行/溢出/图位（本机无渲染器时必做）

## 设计 token / schema / 骨架明细
见 [references/style_form.md](references/style_form.json) ·
[references/content_schema.md](references/content_schema.md) ·
[references/structure_recipe.md](references/structure_recipe.md) ·
[references/标杆蓝图_dili.md](references/标杆蓝图_dili.md) ·
[references/template_spec.json](references/template_spec.json)

## 已验证用例
| 讲次 | 类型 | 产出 | 验证 |
|---|---|---|---|
| 第2讲 季风环流的形成与气候 | 选择题+主观题混合 | **79页** | 与参考PPT逐页对账精确一致(封面1+考点分隔2+难度档分隔6+选择36+主观34)；样式/图/答案全验证 |

## 经验坑（必读）
- **几何复刻 > 固定槽位**：参考PPT 人工逐页排版(材料宽/题干Y/图位/星数逐页不同)，固定槽位必然重叠/出框。必须 extract_layout.py 抓全页精确坐标，build 按页序回填。**禁止重新引入自适应缩字号**(曾因把"缩放下限"当字号算出 sz240)——字号恒取 layout(20)。
- **行距 1.5 倍**：题源/材料/题干/选项/答案正文均 1.5 倍行距(`p.line_spacing=1.5`)，页码/「参考答案」标题 1.0；行距错了整页观感就不对。值在 style_form.json 各样式 `ls` 字段。
- **选项横向分组**(避免竖排出框)：按最长选项内容长度(去空格)定每行个数——≤4字→4个/行、≤9字→2个/行(A B / C D)、否则1个/行；行内用制表符分列，正确选项仍单独染红。
- **难度星内联**：★ 按参考逐页星数(基础3/能力4)**内联在题干首行末尾**(蓝 4B8DB5 文字)，不要用浮动星形(绝对坐标对不齐文本流→偏移/重叠)。
- **选择题揭示=正确选项染红**(非另起【答案】行)；解析+待师审入**备注栏**，画面只标红选项(对齐参考PPT)。
- **以参考PPT 为底板**(`--ref`)继承母版：蓝边框(矩形6,4B8DB4)/「林潇潇洒洒」logo/老师立绘 在 slide master 上，逐页 dump 抓不到、需从母版继承；clear 原页要 drop_rel 否则部件撞名。
- **图是 VML imagedata**（`v:imagedata@r:id` GUID式rId），非 DrawingML `a:blip`；抽取器遍历段内所有 `r:id`/`r:embed` 兼容两者，否则图全丢。
- **图片相对路径**：content.json 的 `assets/...` 相对 content.json 目录，build 以 `--content` 父目录为基准解析，否则图静默丢失。
- **流水题号**：选择题每小问占1号、主观题整题占1号(多小问共享)，逐考点重置——复刻参考PPT页序的关键。
- **定稿PDF 不可作答案源**：纯扫描图(每页1图0字符)抽不出；主观题答案从参考PPT harvest，选择题答案 AI 待师审。
- **取材边界**：只渲染「会运用」题目，「学知识/考情总览」知识讲解与知识图不进课件(对齐参考PPT)。
- **校对铁律**：内容页数==layout页数；字号恒20无缩放；选项不出框；星贴题干不压选项；图都落页。
