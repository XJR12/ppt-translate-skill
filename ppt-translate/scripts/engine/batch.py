"""Inventory and sequentially initialize a fixed list using the existing queue."""
import os
from pathlib import Path
import subprocess
import zipfile

import flow

STOPS = {"准备": "建包后交接，不领包", "翻译": "提交后停，不审核或发布",
         "全流程": "完成核验和交付后停", "样稿": "只交指定页样稿，不发布全稿"}


def parser(sub):
    p = sub.add_parser("batch", help="固定目录或多文件清单，逐份准备任务")
    p.add_argument("inputs", nargs="*", type=Path)
    p.add_argument("--exclude", action="append", type=Path, default=[])
    p.add_argument("--stage", choices=STOPS, help="本轮约定，命令仅执行准备；审核直接用 status 或 audit.py")
    p.add_argument("--by", help="本轮执行分工")
    p.add_argument("--scope", default="", help="用户指定的局部页段或更早的停止条件，仅记录")
    p.add_argument("--images-root", type=Path, help="按 unit01/1.png 等组织的原页")
    p.add_argument("--converted-root", type=Path, help="旧 PPT 的外部转换副本，如 unit01.pptx")
    mode = p.add_mutually_exclusive_group()
    mode.add_argument("--plan", action="store_true", help="仅固定清单、编号和原件摘要")
    mode.add_argument("--resume", action="store_true", help="核对清单并只补未建项目")


def discover(inputs, exclude):
    config = flow.settings()
    blocked = {flow.BASE, Path(config.get("output", flow.BASE / "output")).resolve()}
    blocked.update(p.expanduser().resolve(strict=True) for p in exclude)
    found = set()

    def allowed(path):
        return not any(path.is_relative_to(d) for d in blocked)

    def fail(error):
        raise error

    for item in inputs:
        item = item.expanduser().resolve(strict=True)
        flow.require(allowed(item), f"输入位于工作区、交付目录或排除项中 {item}")
        if item.is_file():
            flow.require(item.suffix.lower() in (".ppt", ".pptx") and not item.name.startswith("~$"),
                         f"需要课件文件 {item}")
            found.add(item)
            continue
        for directory, dirs, names in os.walk(item, onerror=fail):
            here = Path(directory)
            if not allowed(here.resolve()) or {"ppt.py", "flow.py", "review.py"} <= set(names):
                dirs.clear()
                continue
            dirs[:] = [d for d in dirs if not (here / d).is_symlink()
                       and (here / d).resolve() == here / d and allowed(here / d)]
            for name in names:
                path = here / name
                if (path.suffix.lower() in (".ppt", ".pptx") and not name.startswith("~$")
                        and not path.stem.endswith("（中文版）") and not path.is_symlink()
                        and allowed(path)):
                    found.add(path)
    flow.require(found, "没有找到 PPT/PPTX 原件，请核实输入与排除项")
    return sorted(found, key=lambda p: (str(p).casefold(), str(p)))


def run(args):
    plan = flow.BASE / "batch.json"
    if args.resume:
        flow.require(not (args.inputs or args.exclude or args.stage or args.by or args.scope),
                     "续建沿用原清单，不接受新范围或分工")
        data = flow.read(plan)
    else:
        flow.require(args.inputs and args.stage and (args.by or "").strip(), "请提供输入、--stage 和 --by")
        flow.require(args.stage != "样稿" or args.scope.strip(), "样稿需用 --scope 记录指定课件及页段")
        flow.require(not plan.exists() and not flow.jobs(), "已有项目，请使用 status 或 batch --resume")
        paths = discover(args.inputs, args.exclude)
        data = dict(stage=args.stage, by=args.by, stop=STOPS[args.stage], scope=args.scope or "全部",
                    decks={f"unit{i:02d}": dict(file=flow.relative(p, flow.BASE), sha256=flow.digest(p))
                           for i, p in enumerate(paths, 1)})
        with plan.open("x", encoding="utf8") as f:
            f.write(flow.dump(data))
    print("建包时约定", data["stage"], data["by"], data["scope"], data["stop"])
    pending = []
    for key, entry in data["decks"].items():
        path = (flow.BASE / entry["file"]).resolve()
        print(key, path, entry["sha256"])
        flow.require(flow.digest(path) == entry["sha256"], f"{key} 原件变化，停止续建")
        d = flow.job(key)
        if d.exists():
            m = flow.manifest(d)
            flow.source(d, m)
            flow.require((d / m.get("legacy", m["source"])).resolve() == path
                         and m.get("legacy_sha256", m["sha256"]) == entry["sha256"],
                         f"{key} 已被其他原件占用")
            print(key, "已初始化，保留全部状态")
        else:
            pending.append((key, path))
    if args.plan:
        return
    failures = []
    for key, path in pending:
        images = args.images_root / key if args.images_root else None
        converted = (args.converted_root / (key + ".pptx")
                     if args.converted_root and path.suffix.lower() == ".ppt" else None)
        try:
            flow.init(key, path, data["scope"], images, converted,
                      expected=data["decks"][key]["sha256"])
        except (OSError, ValueError, KeyError, SyntaxError, zipfile.BadZipFile, subprocess.CalledProcessError) as exc:
            print(key, "未建包", exc)
            failures.append(key)
    flow.require(not failures, "请修复后 batch --resume：" + ", ".join(failures))
    print("准备完成。按本轮实际指派交接，未自动领包或派发。")
