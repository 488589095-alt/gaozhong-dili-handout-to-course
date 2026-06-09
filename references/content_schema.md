# content.json / answers.json / ai_scaffold.json / layout.json schema（地理）

## layout.json（extract_layout.py 产出，几何复刻底图）
```jsonc
[ { "idx": 3, "kind": "choice_q",
    "roles": {                            // 各角色的精确坐标(英寸)+字号(恒20)
      "page":   {"L":8.77,"T":0.22,"W":1.07,"H":0.26,"sz":9.8},
      "source": {"L":0.17,"T":0.55,"W":6.66,"H":0.60,"sz":20},
      "material":{"L":0.17,"T":1.02,"W":5.95,"H":2.62,"sz":20},  // 无侧图时 W≈9.71
      "stem":   {"L":0.31,"T":3.52,"W":9.38,"H":2.12,"sz":20}    // 题干Y随图高逐页变
    },
    "images": [{"L":6.18,"T":1.19,"W":3.50,"H":2.32}],           // 图矩形(逐张)
    "stars":  [{...},{...},{...}] } ]                            // 星数=难度(基础3/能力4)
```
build 按页序 1:1 用 layout[i] 的 roles/images/stars 几何回填我的内容；缺某角色用 build 内置 DEF 兜底。



## content.json（extract_handout.py 产出，A 类讲义直出）
```jsonc
{
  "lecture_no": "第二讲", "subject": "【自然】", "title": "季风环流的形成与气候",
  "grade": "高三地理",
  "end": {"big": "本节课结束", "small": "下节课我们\n再见啦～"},
  "kaodian": [                          // 考点(H1，排除"考情总览")
    {
      "name": "季风环流与气候",
      "tiers": [                        // 难度档(H3：基础巩固/能力拔高/高考演练)
        {
          "name": "基础巩固",
          "questions": [
            {
              "no": "1", "is_example": false,   // is_example=讲义"例N"前缀
              "source": "2024 • 福建龙岩名校高三上期中",   // 题源(渲染为红)
              "qtype": "choice",                 // choice=有ABCD / essay=主观题
              "material": ["季风是指…", "…"],    // 材料/语境(渲染楷体)；可多段
              "images": ["assets/imageXXX.jpg"], // 就近绑定的题图(VML/DrawingML均抽)；可多张
              "subqs": [                          // 小问(拍平成两页式题数)
                {"stem": "(1)与气压带…", "options": ["A．…","B．…","C．…","D．…"]}
              ]
            }
          ]
        }
      ]
    }
  ]
}
```
- 选择题 `options` 非空；主观题 `options=[]`。
- 拍平小问数 = Σ subqs，应等于参考PPT「题目页+揭示/答案页」对数。

## answers.json（extract_answers.py 从参考PPT harvest）
```jsonc
{
  "essay_answers": [                    // 仅主观题(选择题参考PPT无文本答案)
    {"source": "2024 • 北京西城二模", "stem": "与特立尼达岛相比…",
     "stem_norm": "与特立尼达岛相比多巴哥岛旱季…",   // 规范化匹配键
     "page": 19, "answer": "多巴哥岛规模小…"}        // 参考PPT 真值
  ],
  "page_by_source": {"2024 • 福建龙岩名校高三上期中": 15, ...}  // 题源→讲义页码(补docx缺失)
}
```

## ai_scaffold.json（AI 生成，C 类，★全部待师审★）
```jsonc
{
  "choice_answers": [                   // 仅选择题(讲义/PPT均无)
    {"source": "2024 • 福建龙岩名校高三上期中",
     "stem": "(1)与气压带和风带季节性移动有关的季风区是",  // 首行即可(build 取首行规范化匹配)
     "answer": "B", "analysis": "南亚西南季风…",
     "fig_dependent": true}             // 强依赖图判读→审核清单重点核对
  ]
}
```
- build 按 `(source, 规范化首行stem)` 匹配 content 小问；缺失则揭示页【答案】留空（提示需补 AI）。
- 每条须落入《AI生成内容审核清单.md》。
