"""生成一份含错误直接格式的虚构仓储简报，只允许写入新文件。"""
import sys
from pathlib import Path

from docx import Document
from docx.shared import Pt, RGBColor

doc = Document()
for style in ("Title", "Heading 1"):
    doc.styles[style].font.color.rgb = RGBColor(0, 0, 0)
    doc.styles[style].font.bold = False
doc.add_heading("南库日班交接简报", 0)
doc.add_paragraph("2026 年 6 月 18 日，日班完成 86 托入库、74 托出库。交班时账面库存为 432 托，实盘与账面一致。").runs[0].font.size = Pt(19)
doc.add_heading("一、库存核对", 1)
doc.add_paragraph("早班结存 420 托。日班净增 12 托，其中东区增加 14 托，西区减少 2 托。下表按库区列示，单位为托。")
table = doc.add_table(rows=4, cols=5)
for i, values in enumerate([("库区", "开班", "入库", "出库", "交班"),
                            ("东区", 240, 52, 38, 254),
                            ("西区", 180, 34, 36, 178),
                            ("合计", 420, 86, 74, 432)]):
    for cell, value in zip(table.rows[i].cells, values):
        cell.text = str(value)
        cell.paragraphs[0].alignment = 1
        cell.paragraphs[0].paragraph_format.space_before = Pt(3)
        cell.paragraphs[0].paragraph_format.space_after = Pt(3)
doc.add_heading("二、异常处理", 1)
doc.add_paragraph("西区收货时发现 2 托外箱受潮。日班已将货物移至待检位，未计入本班入库量。质检记录与现场标签一致，夜班放行前须核对复检结果。")
doc.add_paragraph("东区 3 号月台的扫码器曾短时断连。更换连接线后连续试扫 20 次，单号均与系统记录一致。备用扫码器留在值班室。")
doc.add_heading("三、夜班安排", 1)
doc.add_paragraph("夜班首车预计于 20 时到达，装车量为 16 托。请先核对东区备货位的托盘标签和装车单，再安排车辆靠台。")
doc.add_paragraph("交接范围包括南库东区、西区及待检位。本文为排版验收使用的模拟记录，不含真实业务数据。")
with Path(sys.argv[1]).open("xb") as output:
    doc.save(output)
