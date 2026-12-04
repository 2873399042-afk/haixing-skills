"""在 64 位 Windows 的仓库根目录执行，生成便携 ZIP。"""
import shutil
import subprocess
import sys
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from docx import Document

root = Path(__file__).resolve().parents[1]
build = root / "build" / "desktop-assets"
build.mkdir(exist_ok=True, parents=True)
assets = root / "assets"
doc = Document(assets / "感统教案模板.docx")
for row in doc.tables[-1].rows[4:]:
    for cell in row.cells:
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.text = ""
doc.save(build / "感统教案模板.docx")
shutil.copyfile(assets / "活动库.json", build / "活动库.json")
subprocess.run([sys.executable, "-m", "PyInstaller", "--clean", "--noconfirm", "--onedir", "--windowed",
                "--name", "小海星教案", "--paths", str(root), "--add-data", f"{build};assets",
                str(root / "desktop" / "windows_app.py")], cwd=root, check=True)
folder = root / "dist" / "小海星教案"
(folder / "使用说明.txt").write_text(
    "小海星感统教案 · Windows 10/11 x64\n\n"
    "请先完整解压文件夹，再双击「小海星教案.exe」。「_internal」需和程序放在一起。\n"
    "新建教案：填写学员、月份，每行输入一节课，例如 12.8 9:00-10:00。\n"
    "点击生成，选择保存位置。Word 用于查看或打印，同名 .plan.json 用于下次改单。\n"
    "局部重出：打开 .plan.json，选择课次和修改项目，另存修订版。\n"
    "程序在本机生成文件，无需登录账号。\n", encoding="utf-8-sig")
with ZipFile(root / "dist" / "sensory-lesson-plan-windows-x64.zip", "w", ZIP_DEFLATED) as archive:
    for file in folder.rglob("*"):
        if file.is_file():
            archive.write(file, file.relative_to(folder.parent))
