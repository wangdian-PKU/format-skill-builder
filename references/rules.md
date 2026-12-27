# 从证据形成规则

## 查证

先做一张工作清单。每项记录适用对象与版本、要求、来源定位、强制性、冲突及处理结果。始终区分规范中的示例文字和要求。把学校、医院、企业、政府部门的具体惯例留在各自的技能包中。

1. 页面和节。核对纸张、方向、版心、页边距、装订线、页眉页脚距离、封面留空、奇偶页、重启点及续编。有目录控件时检查其中的分节符。节号是物理位置，不能用样例的第几节替代“从正文开始”这样的语义边界。
2. 角色和段落。核对标题层级、大纲、正文、中西文字体、字号、颜色、行距、缩进、段间距、对齐、分页和孤行。检查原生样式、继承、直接格式、字符样式、主题字体和网格是否叠加。Word 的 sz 单位为半磅，页面长度和固定行距为 1/20 磅，自动行距 240 表示单倍。
3. 业务内容结构。核对必需的封面栏目、编号、声明、目录、图表、脚注、公式、交叉引用、附件、标识和签章。只记录字段及约束。示例身份、金额、签名、标识等不自动获得复用权。缺少事实须留空并判断是否影响正式交付。
4. 只有样例时，比较多处同类段落的实际共同特征。区分封面与内页、标题与正文、局部强调与全局要求。记录不确定性。图片只能证明可见特征，不能据此断定精确字体、字号或隐含样式。样例中偶然的换行、空白页和溢出不能视为要求。

PDF 用 pages 的物理页码与印刷页双定位。DOCX 的 sections 记录各节范围和页面参数，paragraphs 包含表格与控件中的段落，formats 是从零开始的属性索引，styles 提供继承线索。HTML 只提供静态线索，要与实际页面比较。文件超限或格式不可读时，先安全分卷或使用本地阅读工具，保持原始页码定位。

## 规则文件

规则由智能体写入 UTF-8 JSON。以下是一个假设的采购验收单示例，各值不作通用默认值。

```json
{
  "name": "receiving-record-v2",
  "scope": "仓库采购验收单 2026 年第二版，限采购到货验收",
  "page": {"width_cm": 21, "height_cm": 29.7, "left_cm": 2.5, "right_cm": 2.5},
  "styles": {
    "title": {"east_asia": "黑体", "size_pt": 16, "align": "center", "no_border": true},
    "body": {"east_asia": "宋体", "latin": "Times New Roman", "size_pt": 12, "line_pt": 20}
  },
  "style_map": {"验收记录正文": "body"},
  "page_numbers": "decimal",
  "word_checks": ["末页保留验收人和日期两栏，不能沿用模板签名"],
  "pdf_checks": ["逐页核对明细表与签字栏无裁切"],
  "basis": {
    "page": ["明文", "验收规范 v2 第 1 条"],
    "styles.title": ["样例", "获准参考样例第 1 页标题"],
    "styles.body": ["明文", "验收规范 v2 第 2 条"],
    "style_map": ["样例", "模板段落样式表"],
    "page_numbers": ["明文", "验收规范 v2 第 3 条"],
    "word_checks": ["明文", "验收规范 v2 第 4 条"],
    "pdf_checks": ["偏好", "本次委托明确要求保留完整签字栏"]
  }
}
```

- name 为最多 64 字符的小写英文、数字和单连字符。scope 写清机构、文类、版本和触发边界，不含个人信息。basis 覆盖每个规则，键为点分路径，数组从 0 起。父级可覆盖同一出处的全部子项，细项可另标来源。标记从“明文、样例、偏好、默认”四种中选择。来源写最小可复核定位，必要时加文件摘要和裁定理由，不复制大段原文或私人路径。
- page 可设 width_cm、height_cm、top_cm、bottom_cm、left_cm、right_cm、header_cm、footer_cm。header_text 可设固定页眉，page_numbers 可设居中页码 decimal、upperRoman、lowerRoman。sections 数组按现有节从 1 起，示例 `[{"index":2,"page_numbers":"upperRoman","start":1},{"index":3,"page_numbers":"decimal","start":1}]`。仅在节结构稳定时使用。未给 start 保留原值，续编时核对不存在旧的重启参数。
- styles 角色可用 title、heading1 至 heading9、body、table、caption、header、footer。属性有 east_asia、latin、size_pt、bold、color（六位 RGB）、no_border（true 去装饰边框）、align（left、right、center、justify）、before_pt、after_pt、first_line_pt（负数为悬挂）、keep_next，以及互斥的 line_pt 和 line_multiple。style_map 用原稿段落样式名或 ID 映射到角色。table_style 仅支持 three_line。未指定属性保留原稿。
- style_map 中的样式名按完整名称匹配。若有 `Quote` 和 `Quote.Price` 两个样式，`style_map.Quote` 的出处只适用于前者。可以分别标注出处，也可在两者依据相同时统一标注 `style_map`。
- assets 是必需静态图片的文件名数组。仅 PNG 或 JPEG，单张不超过 4000 万像素，名称由文字、数字、短横线或下划线组成。将授权图片直接放在素材目录中，避免符号链接。先检查图像可见内容。缺少图片时可先保存规则，已有图片损坏或含多帧时需先更换再打包。不把授权信息、字体文件和原始文档放入包。
- word_checks 与 pdf_checks 为智能体须逐条执行并验证的要求数组。复杂分节、表格列宽、校徽位置、特殊附件、编号联动等未由脚本直接执行的规则必须保留在这里，写明应该怎样制作和检验。不得漏掉难执行的规定。仅当硬要求明确满足才记录证据。
