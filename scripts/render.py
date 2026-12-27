"""Export only a staged, checked DOCX, never the user's source."""
import os
import shutil
import subprocess
import sys
from pathlib import Path


def _word(docx, pdf):
    import pythoncom
    import win32com
    win32com.__gen_path__ = str(docx.parent / "com-cache")
    from win32com.client import dynamic

    instance = pythoncom.CoCreateInstance("Word.Application", None,
                                          pythoncom.CLSCTX_LOCAL_SERVER, pythoncom.IID_IDispatch)
    word = dynamic.Dispatch(instance)
    if word.Documents.Count or word.Visible:
        raise RuntimeError("未获得独立的隐藏 Word 实例，已停止")
    try:
        if not Path(word.Path, "WINWORD.EXE").is_file() or word.Name != "Microsoft Word":
            raise RuntimeError("Word.Application 指向其他软件，请核查 Office 注册和解释器位数")
        word.AutomationSecurity = 3
        word.DisplayAlerts = 0
        # 禁用转换确认，只读打开，且不加入最近使用的文件。
        doc = word.Documents.Open(str(docx), False, True, False)
        try:
            doc.Repaginate()
            doc.ExportAsFixedFormat(str(pdf), 17)
            return f"{word.Name} {word.Version} ({word.Build})"
        finally:
            doc.Close(0)
    finally:
        word.Quit(0)


def render(docx, pdf):
    docx, pdf = docx.resolve(), pdf.resolve()
    if pdf.exists() or pdf != docx.with_suffix(".pdf"):
        raise ValueError("请为校样使用新的同名 PDF 路径")
    if sys.platform == "win32":
        try:
            return _word(docx, pdf)
        except Exception as exc:
            raise RuntimeError(f"Microsoft Word 导出失败，请检查 64 位 Word 与 pywin32。{exc}") from exc
    soffice = shutil.which("soffice")
    if not soffice:
        raise RuntimeError("缺少 LibreOffice soffice，请在具备该工具的本机环境重新导出")
    profile = docx.parent / "lo-profile"
    profile.mkdir()
    result = subprocess.run([soffice, "-env:UserInstallation=" + profile.as_uri(), "--headless",
                             "--convert-to", "pdf", "--outdir", str(pdf.parent), str(docx)],
                            capture_output=True, timeout=120, env={**os.environ, "HOME": str(profile)})
    if result.returncode or not pdf.is_file():
        raise RuntimeError("LibreOffice 未生成校样，请检查文档兼容性和 PDF 导出组件")
    return "LibreOffice"
