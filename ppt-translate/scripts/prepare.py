"""Provision a separate offline workspace. Never merge into existing work."""
import argparse
from pathlib import Path
import shutil
import sys

HERE = Path(__file__).resolve().parent
ENGINE = HERE / "engine"
FILES = ("ppt.py", "ppt.cmd", "slides.py", "review.py", "flow.py", "selftest.py",
         "export.ps1", "requirements.txt", "reference.example.tsv", "audit.py")

def prepare(path):
    dest = path.expanduser().resolve()
    if dest.is_relative_to(HERE.parent):
        raise ValueError("项目必须放在 Skill 目录以外")
    inputs = {name: ENGINE / name for name in FILES}
    for ref, name in (("handoff.md", "README.md"), ("workers.md", "workers.md"),
                      ("acceptance.md", "acceptance.md")):
        inputs[name] = HERE.parent / "references" / ref
    for file in inputs.values():
        if not file.is_file():
            raise FileNotFoundError(file)
    if dest.exists() and any(dest.iterdir()):
        raise ValueError("目录已有内容。已有项目请在原目录执行 ppt.cmd status，新项目请另选空目录")
    dest.mkdir(parents=True,exist_ok=True)
    for name, file in inputs.items():
        with file.open("rb") as src, (dest / name).open("xb") as out:
            shutil.copyfileobj(src, out)
    print("工作区", dest)
    print("进入该目录，运行 ppt.cmd selftest 或 python selftest.py，再初始化原稿。")

if __name__ == "__main__":
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument("directory", type=Path)
    try:
        prepare(p.parse_args().directory)
    except (OSError,ValueError) as e:
        sys.exit(str(e))
