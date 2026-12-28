# Format Skill Builder

![上班族正为排版发愁，机器人按样稿整理标题和表格，交出 Word 和 PDF。下次写新稿还能复用同一套规则。](docs/formatting-comic.png)

**给一份样稿或格式指南，让智能体把排版规则做成下次还能用的技能。** 换一份新稿，沿用这套技能就能统一标题、行距、页码和表格，生成可编辑的 Word 和供逐页检查的 PDF 校样。

[下载当前源码](https://github.com/wangdian-PKU/format-skill-builder/archive/refs/heads/main.zip) · [下载已发布的精简包](https://github.com/wangdian-PKU/format-skill-builder/releases/latest/download/format-skill-builder.zip) · [阅读排版规则](references/rules.md) · [查看验收记录](docs/acceptance.md)

## 硕士论文排版演示

导师补了一节，论文要从头排吗？这段 60 秒的视频用一篇模拟硕士论文对照排版前后的目录、页码和三线表，再演示如何把同一套规则用到修订稿上。

[<img src="docs/campus-demo.webp" alt="点击下载《论文排版，终于有救了！》校园篇演示视频" width="560">][campus-demo]

**[下载校园篇演示视频（MP4 · 1080p · 48.5 MB）][campus-demo]**

[campus-demo]: https://github.com/wangdian-PKU/format-skill-builder/releases/download/v0.1.0/format-skill-builder-campus.mp4

## 适用场景

从论文送审、基金申报到多人合编投标文件，都可以先用指南或合格样稿建立一套排版规则。换稿、返修或汇总章节时，直接复用同一套规则。

| 场景 | 建议提供的材料 | 排版与复核重点 |
| --- | --- | --- |
| **硕博学位论文** | 学校写作指南、院系硕士或博士论文模板 | 中英文摘要、分级标题、自动目录、奇偶页眉、前置页与正文页码切换 |
| **国家自然科学基金（国自然）申请书** | 申报年度对应项目类型的撰写提纲和正文模板 | 保留规定标题和提示语，统一正文、图表与参考文献格式，核对篇幅要求 |
| **中英文期刊与会议论文投稿** | 目标期刊或会议的投稿指南、Word 模板 | 作者与单位信息、摘要、关键词、图表题注、参考文献体例 |
| **科研项目结题报告与验收材料** | 项目主管单位的结题模板、验收清单 | 合并多人稿件时统一标题层级、成果清单、经费表格和附件编号 |
| **研究报告与数据分析报告** | 课题组写作规范、往期定稿 | 统一中西文字体、三线表和图注格式，核对数值、单位与分组的对应关系 |
| **投标文件与技术方案** | 招标文件中的格式要求、指定响应模板 | 分册目录、条款编号、响应表、页眉页脚及签章预留位置 |
| **部门简报、工作周报与年度总结** | 经过审核的往期报告、部门统一模板 | 复用栏目标题、段落间距、指标表格和页码，统一各部门来稿 |

只有样稿也可以开始，智能体会标明哪些规则来自样稿推断。**正式提交前，请按学校、期刊或项目主管单位的最新要求复核。** 如果申报系统重新生成了 PDF，还需检查最终页数、图表位置和分页。

## 如何使用

解压后，将包含 `SKILL.md`、`scripts` 和 `references` 的目录交给支持技能的智能体，或直接指定本仓库的 [SKILL.md](SKILL.md)。精简包只含运行文件。要使用本页的最新复核流程、示例和测试，请下载当前源码。

**首次建立规范**时，可以同时交给智能体一份待排稿。

> 使用 format-skill-builder，读取《仓储部交接规范》和样稿，生成 warehouse-shift-v1。按这套规范排版今天的交接简报，保留原文、数字和表格顺序。检查字体、页码和表格后交付 Word 与 PDF。

**再次使用**时，只需提供生成的技能包和新稿。

> 使用 warehouse-shift-v1 排版今晚的交接简报。遇到缺失的硬性条件，列出位置和解决办法。

## 技术架构

系统分两次运行。生成器把格式要求写入 `rules.json`。每套排版技能自带这份规则、执行脚本和复核说明，可在另一台满足运行条件的电脑上独立使用。

```mermaid
flowchart LR
    subgraph Gen["生成技能 · 每版规范一次"]
        direction TB
        A["指南、模板或样稿"] --> B["提取规则线索并定位出处"]
        B --> C["智能体判断规则适用范围"]
        C --> D["写入 rules.json 并预检"]
        D --> E["打包独立排版技能"]
    end
    subgraph Run["执行排版 · 每份稿件一次"]
        direction TB
        F["排版技能和新稿"] --> G["检查字体与素材"]
        G --> H["导入稿件并应用版式"]
        H --> I["重读 DOCX 核对内容"]
        I --> J["渲染 PDF 并核验字体"]
    end
    subgraph Review["检查与交付"]
        direction TB
        K["读取 report.json"] --> L["智能体逐页复核"]
        L --> M{"硬性条件满足？"}
        M -->|是| N["复制合格文件到 delivery"]
        M -->|否| O["修复后重检或报告缺项"]
    end
    Gen --> Run
    Run --> Review
    classDef step fill:#ffffff,stroke:#94a3b8,color:#172b40
    classDef file fill:#e6f1ff,stroke:#4276a5,color:#123e66
    classDef pass fill:#d9f4e6,stroke:#27885c,color:#10462e
    classDef hold fill:#fff0d8,stroke:#b67522,color:#713d06
    class A,B,C,F,G,H,I,J,K,L,M step
    class D,E file
    class N pass
    class O hold
    style Gen fill:#f1f6fc,stroke:#99b4d4,color:#16375a
    style Run fill:#f4f7fa,stroke:#a2b3c3,color:#16375a
    style Review fill:#f0f8f5,stroke:#8aafa3,color:#16375a
    linkStyle default stroke:#61788e,stroke-width:1.5px
```

| 环节 | 主要实现 | 负责的工作 |
| --- | --- | --- |
| 采集证据 | [extract.py](scripts/extract.py) | 读取 PDF 页、Word 节与样式、网页和文字。标记需要视觉核对的图片及扫描页。 |
| 归纳与预检 | [规则说明](references/rules.md) · [rules.py](scripts/rules.py) | 智能体判断版本、适用范围和优先级。脚本检查字段、来源覆盖、字体、素材和 PDF 依赖。 |
| 生成技能 | [build.py](scripts/build.py) | 将技能入口、规则、运行脚本和获准使用的素材写入新目录。 |
| 导入与改排 | [intake.py](scripts/intake.py) · [layout.py](scripts/layout.py) | 导入可编辑内容，用 python-docx 和 Word 的 XML 属性设置页面、分节、样式、页码和三线表。保存后比较内容指纹。 |
| 渲染与检查 | [render.py](scripts/render.py) · [proof.py](scripts/proof.py) | 导出 PDF，检查字形、字体嵌入、正文和表格中的数字顺序、疑似空白页和越界。动态域前后的普通文字仍参与检查。 |
| 分项交付 | [format_doc.py](scripts/format_doc.py) · [复核流程](references/workflow.md) | 核对本次复核编号、必查项及文件指纹。只交付 Word 时，仍会核验逐页复核所依据的 PDF。 |

**规则要对应文档部位。** 例如，模板可能在缩略词表前重启页码，指南却要求正文第一章从 1 开始。生成器先确定正文起点，不能把模板中的第四节直接套用到每份新稿。每条规则通过 `basis` 保留出处，便于核对或更新。

## 输入和运行条件

| 用途 | 支持范围 |
| --- | --- |
| 提取规范 | PDF、DOCX、静态 HTML、Markdown、纯文本、图片和用户说明 |
| 导入待排稿 | DOCX、UTF-8 文本、Markdown、静态 HTML、简单文本 PDF |
| 交付 | 可独立复用的技能包、可编辑 DOCX、PDF 校样。三项分别验收。 |

使用 Python 3.10 或更高版本。在项目虚拟环境中安装所需依赖。

```shell
python -m pip install python-docx==1.2.0 lxml pypdf Pillow pdfplumber
```

- Windows 导出校样需要 Microsoft Word 和 `pywin32`。安装 Python 接口可运行 `python -m pip install pywin32`。
- 其他平台的渲染路径使用 LibreOffice 的 `soffice` 和 fontconfig 的 `fc-list`。当前实测环境为 Windows 和 Microsoft Word。
- 导入 Markdown 或 HTML 需要支持 `--sandbox` 的 Pandoc。逐页查看校样可使用 Poppler 的 `pdftoppm`。扫描件和复杂 PDF 需要智能体识别、重建并逐页比对。

## 用示例验证

从源码仓库根目录运行。示例使用[模拟仓储规范](tests/brief.md)和[已归纳的规则](tests/brief.json)。第一条命令输出证据，第二条命令检查已归纳的规则。实际使用时由智能体完成两者之间的判断。

```shell
python -B -X utf8 scripts/extract.py tests/brief.md
python -B -X utf8 scripts/build.py tests/brief.json --preflight
python -B -X utf8 scripts/build.py tests/brief.json --out .runs/demo
python -B -X utf8 tests/brief_source.py .runs/demo/input.docx
python -B -X utf8 .runs/demo/warehouse-shift-v1/scripts/format_doc.py --source .runs/demo/input.docx --out .runs/demo/check
```

每次重跑请换用新目录。生成的技能位于 `.runs/demo/warehouse-shift-v1/`。打开 `.runs/demo/check/report.json`，查看 `blocked` 和 `review`。把本次 `review_id` 复制到复核记录，按[复核流程](references/workflow.md)填写逐项证据。出现 `numbers` 时，请对照原稿核实数值与段落、表格行列的对应关系。只有 `delivery/` 中的文件通过了交付检查。

运行测试还需 ReportLab。涉及本地对照材料或特定字体的测试在条件不满足时会跳过。

```shell
python -m pip install reportlab
python -B -X utf8 -m unittest discover -s tests -v
```

## 交付边界

- 缺少必用字体或素材时，技能包可以先生成，Word 和 PDF 成稿暂停交付。程序不会自动安装或替换字体。
- PDF 导出失败时，只有独立核实 Word 的实际字体和分页，才能单独交付 Word。脚本能检查复核记录是否齐全，记录的真实性需要执行者负责。
- 特殊封面、目录落页、跨页图表和复杂交叉引用需要智能体结合原稿处理。导入后的内容指纹不能证明扫描识别或格式转换完全正确。
- 源文件和旧版本保留在原处。提取结果可能含原文，请留在受控工作区。分享技能包前检查规则、出处和授权素材，避免带入私人信息。

[术语表](GLOSSARY.md) · [独立技能包的设计取舍](docs/adr/0001-portable-skills.md) · [分项验收的设计取舍](docs/adr/0002-separate-deliveries.md)
