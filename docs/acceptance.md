# 首版验收记录

## 结论与复用

生成器位于仓库根目录。分发时使用 dist 下的独立压缩包，避免把测试稿和检查目录带给其他人。向支持 SKILL.md 的智能体提供技能路径及材料即可。例如，使用 format-skill-builder 读取部门规范和通过审批的样例，生成一套独立技能，并直接改排本次原稿。后续稿件可以只指定生成的技能。

智能体负责阅读规则、区分适用范围、解决非结构化问题、逐页复核和修复。脚本负责提取可定位证据、预检、打包、执行可表达的规则和检查。本地 Python 环境与中文字体是运行条件，压缩包不附带运行时、字体、私人样稿或北大材料。

## 实测结果

| 场景 | 核对结果 |
|---|---|
| 北大指南与原模板 | 读取 24 页指南和模板 4 节，核对正文中西文字体、固定行距、奇偶页、页眉页脚和重启点。模板有一处分节符位于目录控件内。 |
| 规则适用范围 | 模板前两节页眉距顶 1.5 cm，摘要和正文两节 2 cm。指南从摘要开始要求页眉，适用范围内一致。 |
| 页码冲突 | 模板第 4 节从第 124 个 XML 段落的缩略词表重启，第一章在第 181 段。若采用指南第 8 页，应把缩略词表保留在前置部分，第一章再从 1 开始。 |
| 模拟仓储简报 | 由 tests/brief.md 归纳 tests/brief.json，打包 warehouse-shift-v1。模拟原稿首段 19 磅纠正为 12 磅，10 个段落及 4 行 5 列的原生表格内容和顺序一致。 |
| 实际渲染 | Microsoft Word 16.0.19127 导出一页 A4 校样。逐页检查标题、三线表、文字、页码与裁切。移除默认标题蓝线后复测通过。可见非空字符使用宋体、黑体和 Times New Roman，均嵌入。 |
| 独立复用 | 另一智能体依据技能说明建立售后服务中心 V3 维修记录技能并独立试排。内存往返核对 A4 和边距、正文 12 磅与固定 20 磅，未为该例导出校样。 |
| 故障与分项交付 | 缺字体或素材时两种成稿均暂停。模拟导出失败时须提供独立的 Word 复核记录。缺少逐页复核记录、文件被改动或规则无出处均会阻断对应流程。 |

原目录中的 13 个既有文件在开发前后 SHA-256 一致。测试未执行全盘文件审计。未安装字体、覆盖现有技能或向远端推送。

## 复现

在仓库根目录使用 Python 3.12.16，python-docx 1.2.0、lxml 6.1.1、pypdf 6.21.4、Pillow 13.0.0、pdfplumber 0.11.9、pywin32 310、Pandoc 3.9.0.2。测试另用 ReportLab 4.4.10。测试集 33 项通过，北大对照测试在原件缺席时跳过。下列流程使用全新的运行目录，每次重跑均需换目录名。

```text
python -B -X utf8 -m unittest discover -s tests -v
python -B -X utf8 scripts/extract.py tests/brief.md
python -B -X utf8 scripts/build.py tests/brief.json --preflight
python -B -X utf8 scripts/build.py tests/brief.json --out .runs/demo
python -B -X utf8 tests/brief_source.py .runs/demo/input.docx
python -B -X utf8 .runs/demo/warehouse-shift-v1/scripts/format_doc.py --source .runs/demo/input.docx --out .runs/demo/check
```

按新包中的 references/workflow.md 逐页复核，再凭本次检查的实际证据执行放行。复核记录的真实性由执行智能体负责。复杂扫描件、PDF 阅读顺序和跨页视觉质量无法仅靠脚本证明。未做 macOS、Linux、WPS 或完整北大学位论文成稿验收。
