"""Install or export only the distributable files of the ppt-translate skill."""
import argparse
import hashlib
import os
from pathlib import Path
import sys
import tempfile
import zipfile

ROOT = Path(__file__).resolve().parent
NAME = "ppt-translate"
SOURCE = ROOT / NAME
FILES = (
    "SKILL.md", "agents/openai.yaml", "references/handoff.md", "references/workers.md",
    "references/acceptance.md", "scripts/prepare.py",
    *(f"scripts/engine/{f}" for f in (
        "ppt.py", "ppt.cmd", "flow.py", "review.py", "slides.py", "audit.py",
        "selftest.py", "batch.py", "exchange.py", "export.ps1", "reference.example.tsv", "requirements.txt",
    )),
)

def location():
    return Path(os.environ.get("CODEX_HOME") or Path.home() / ".codex").expanduser() / "skills" / NAME

def payload(folder):
    base = folder.resolve(strict=True)
    data = {}
    for file in FILES:
        path = folder / file
        if not path.resolve(strict=True).is_relative_to(base) or path.is_symlink():
            raise ValueError(f"文件指向技能目录以外或为符号链接：{file}")
        data[file] = path.read_bytes()
    parts = data["SKILL.md"].split(b"---", 2)
    if len(parts) != 3 or b"name: ppt-translate" not in parts[1].splitlines():
        raise ValueError("技能名称不匹配")
    return data

def install():
    data = payload(SOURCE)
    dest = location()
    if dest.exists():
        if all((dest / f).is_file() for f in FILES) and data == payload(dest):
            print(f"已安装相同版本，无需重复操作。{dest}")
            return
        raise ValueError(f"已存在不同版本，未覆盖。请先备份并移走旧目录：{dest}")
    dest.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=dest.parent, prefix=".ppt-install-") as temp:
        stage = Path(temp) / NAME
        for file, blob in data.items():
            path = stage / file
            path.parent.mkdir(exist_ok=True, parents=True)
            path.write_bytes(blob)
        if payload(stage) != data:
            raise ValueError("暂存目录校验失败")
        if dest.exists():
            raise FileExistsError(dest)
        stage.rename(dest)
    print(f"已安装到 {dest}")
    print("新建会话，输入 $ppt-translate 并附上课件与要求。")

def export(folder, target):
    data = payload(folder)
    if target.suffix.lower() != ".zip":
        raise ValueError("输出文件须以 .zip 结尾")
    target.parent.mkdir(exist_ok=True, parents=True)
    with zipfile.ZipFile(target, "x", compression=zipfile.ZIP_DEFLATED) as archive:
        for file, blob in data.items():
            entry = zipfile.ZipInfo(f"{NAME}/{file}")
            archive.writestr(entry, blob, compress_type=zipfile.ZIP_DEFLATED)
    with zipfile.ZipFile(target) as archive:
        if archive.testzip() or any(archive.read(f"{NAME}/{f}") != b for f,b in data.items()):
            raise ValueError("导出校验失败")
    print(f"已导出 {len(data)} 个文件到 {target.resolve()}")
    print("SHA-256", hashlib.sha256(target.read_bytes()).hexdigest())

def main():
    parser = argparse.ArgumentParser(description="安装和导出 PPT 原位翻译 Skill")
    sub = parser.add_subparsers(dest="command",required=True)
    sub.add_parser("install",help="安装到本机 Codex 技能目录，不覆盖旧版本")
    cmd = sub.add_parser("export",help="打包为独立 Skill ZIP")
    cmd.add_argument("--installed",action="store_true",help="导出本机已安装版，默认导出仓库中的版本")
    cmd.add_argument("--output",type=Path,default=ROOT/"dist"/"v2.1.0"/"ppt-translate.zip",help="新 ZIP 的路径")
    args = parser.parse_args()
    if args.command == "install":
        install()
    else:
        export(location() if args.installed else SOURCE,args.output)

if __name__ == "__main__":
    try:
        main()
    except (OSError, ValueError) as error:
        sys.exit(f"操作未完成。{error}")
