"""Provision an empty, self-contained workspace. Never upgrade existing jobs in place."""
import argparse
import importlib
import json
import os
from pathlib import Path
import shutil
import sys

HERE = Path(__file__).resolve().parent
ENGINE = HERE / "engine"
FILES = ("ppt.py", "ppt.cmd", "slides.py", "review.py", "flow.py", "selftest.py",
         "export.ps1", "requirements.txt", "reference.example.tsv", "audit.py",
         "batch.py", "exchange.py")
FIELDS = ("workspace", "output", "zh", "en")


def doctor():
    print("Python", sys.version.split()[0], sys.executable)
    ok = sys.version_info >= (3, 11)
    for line in (ENGINE / "requirements.txt").read_text("utf8").splitlines():
        name, minimum = line.split(">=")
        try:
            version = importlib.import_module("PIL" if name == "Pillow" else name).__version__
            importlib.import_module("PIL.Image" if name == "Pillow" else "lxml.etree")
            print(name, version)
            ok &= tuple(map(int, version.split(".")[:2])) >= tuple(map(int, minimum.split(".")))
        except (ImportError, ValueError) as error:
            print(line, error)
            ok = False
    office = False
    if os.name == "nt" and shutil.which("powershell.exe"):
        import winreg
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"PowerPoint.Application\CLSID"):
                office = True
        except OSError:
            pass
    print("检测到 PowerPoint 注册项，实际导出时验证" if office else
          "未检测到 PowerPoint，需提供逐页 PNG，旧 PPT 另需转换副本")
    if not ok:
        raise ValueError(f"需要 Python 3.11+ 和 {ENGINE / 'requirements.txt'}")


def prepare(path, settings=None):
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
        raise ValueError("已有项目请在原目录执行 ppt.py status，新项目请另选空目录")
    dest.mkdir(parents=True, exist_ok=True)
    for name, file in inputs.items():
        with file.open("rb") as src, (dest / name).open("xb") as out:
            shutil.copyfileobj(src, out)
    if settings:
        with (dest / "project.json").open("x", encoding="utf8") as out:
            json.dump(settings, out, ensure_ascii=False, indent=2)
    print("工作区", dest)
    print("在工作区执行 python -X utf8 selftest.py，再初始化原稿。")


def preferences(path):
    # Only parse literal JSON strings in four Markdown bullets. No executable directives.
    values = {}
    for line in path.read_text("utf-8-sig").splitlines():
        key, sep, value = line.removeprefix("- ").partition(": ")
        if sep and key in FIELDS:
            if key in values:
                raise ValueError("重复设置 " + key)
            values[key] = json.loads(value)
            if not isinstance(values[key], str) or not values[key].strip():
                raise ValueError("无效设置 " + key)
    if not {"workspace", "output"} <= values.keys():
        raise ValueError("配置需包含 workspace 与 output 两个父目录")
    for key in ("workspace", "output"):
        values[key] = str((path.parent / Path(values[key]).expanduser()).resolve())
    return values


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path, nargs="?")
    parser.add_argument("--doctor", action="store_true", help="只检查当前解释器与渲染条件")
    parser.add_argument("--output", type=Path, help="本项目的交付目录")
    parser.add_argument("--zh", help="中文字体")
    parser.add_argument("--en", help="西文字体")
    profiles = parser.add_mutually_exclusive_group()
    profiles.add_argument("--profile", type=Path, help="读取本人指定的 Markdown 偏好")
    profiles.add_argument("--save-profile", type=Path, help="新建 Markdown，复用父目录及字体")
    args = parser.parse_args()
    if args.doctor:
        return doctor()
    if not args.directory:
        parser.error("请指定工作区，或使用 --profile 和新项目名")
    prefs = preferences(args.profile.expanduser().resolve()) if args.profile else {}
    dest = args.directory.expanduser()
    if prefs:
        if dest.name != str(dest) or dest.name in ("", ".", "..") or dest.drive:
            parser.error("使用 --profile 时只给出新项目名")
        dest = Path(prefs["workspace"]) / dest
    dest = dest.resolve()
    output = args.output.expanduser().resolve() if args.output else (
        Path(prefs["output"]) / dest.name if prefs else None)
    if prefs and not args.output and dest == output:
        dest, output = dest / "work", dest / "outputs"
    if output == dest:
        parser.error("工作区和交付目录需要分开")
    config = {"zh": args.zh or prefs.get("zh", "微软雅黑"), "en": args.en or prefs.get("en", "Arial")}
    if any(not font.strip() for font in config.values()):
        parser.error("字体名不能为空")
    if output:
        if output.is_relative_to(HERE.parent) or (output.exists() and not output.is_dir()):
            parser.error("请指定 Skill 以外的交付目录")
        config["output"] = str(output)
    if args.save_profile:
        path = args.save_profile.expanduser().resolve()
        if not output or path.suffix.lower() != ".md" or path.exists() or path.is_relative_to(HERE.parent):
            parser.error("保存偏好需要 --output 和 Skill 以外的新 .md 文件")
    prepare(dest, config)
    if args.save_profile:
        values = dict(config, workspace=str(dest.parent), output=str(output.parent))
        path.parent.mkdir(parents=True, exist_ok=True)
        with path.open("x", encoding="utf8") as f:
            f.write("# PPT 原位翻译偏好\n\n新项目在以下两个父目录下各建同名子目录。父目录相同时再分 work 和 outputs。\n\n")
            for key in FIELDS:
                f.write(f"- {key}: {json.dumps(values[key], ensure_ascii=False)}\n")
        print("已保存偏好", path)


if __name__ == "__main__":
    try:
        main()
    except (OSError, ValueError) as e:
        sys.exit(str(e))
