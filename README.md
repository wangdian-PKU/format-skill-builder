# Format Skill Builder

把一套文档规范做成可重复使用的排版技能。第一次提供指南、Word 模板或合格样稿，智能体提取规则、核对字体和素材，生成独立的技能包。下次只需指定这套技能和新稿件，就能按同一套规则制作可编辑的 Word 和 PDF 校样。

[下载生成器 ZIP](https://github.com/wangdian-PKU/format-skill-builder/releases/latest/download/format-skill-builder.zip) · [查看发布记录](https://github.com/wangdian-PKU/format-skill-builder/releases) · [阅读排版规则](references/rules.md) · [查看验收记录](docs/acceptance.md)

## 如何使用

解压后，将整个 `format-skill-builder` 目录交给支持 `SKILL.md` 的智能体，或直接指定本仓库的 [SKILL.md](SKILL.md)。保留目录中的 `scripts` 和 `references`。下载包只含技能运行文件，示例和测试在源码仓库中。

**首次建立规范**时，可以同时交给智能体一份待排稿。

> 使用 format-skill-builder，读取《仓储部交接规范》和样稿，生成 warehouse-shift-v1。按这套规范排版今天的交接简报，保留原文、数字和表格顺序。检查字体、页码和表格后交付 Word 与 PDF。

**再次使用**时，只需提供生成的技能包和新稿。

> 使用 warehouse-shift-v1 排版今晚的交接简报。遇到缺失的硬性条件，列出位置和解决办法。

只有样稿也可以生成技能。智能体会区分明文规定、样例推断、用户偏好和默认值。若同一部位的有效规定仍有冲突，智能体会列出出处并集中确认。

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
| 渲染与检查 | [render.py](scripts/render.py) · [proof.py](scripts/proof.py) | 调用本地排版软件导出 PDF，检查字形、字体嵌入、数字、疑似空白页和越界。 |
| 分项交付 | [format_doc.py](scripts/format_doc.py) · [复核流程](references/workflow.md) | 汇总阻断原因和必查项。智能体提供逐页证据后，脚本复查规则与成稿指纹，再复制通过检查的文件。 |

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

每次重跑请换用新目录。生成的技能位于 `.runs/demo/warehouse-shift-v1/`。检查 `.runs/demo/check/report.json` 中的 `blocked` 和 `review`，按[复核流程](references/workflow.md)记录实际结果。只有 `delivery/` 中的文件通过了交付检查。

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
